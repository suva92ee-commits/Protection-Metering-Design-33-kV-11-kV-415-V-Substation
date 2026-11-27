import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
from openpyxl.utils import get_column_letter

OUT = "/home/claude/protection-metering-slds/calculations/Protection_Metering_Calcs.xlsx"
FN = "Arial"
LINK_RE = re.compile(r"^=\s*'?[A-Za-z_]+'?!\$?[A-Z]{1,3}\$?\d+$")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
HDR_FILL = PatternFill("solid", fgColor="1F3864")
SEC_FILL = PatternFill("solid", fgColor="D9E2F3")
INP_FILL = PatternFill("solid", fgColor="FFF2CC")
PASS_FILL = PatternFill("solid", fgColor="C6EFCE")
FAIL_FILL = PatternFill("solid", fgColor="FFC7CE")

wb = openpyxl.Workbook()
wb.remove(wb.active)
names = ["Read_Me", "Design_Basis", "Fault_Level", "CT_Sizing", "PT_Selection",
         "Relay_Settings", "Coordination", "Metering_Schedule", "Protection_Schedule"]
S = {n: wb.create_sheet(n) for n in names}
CHECK_RANGES = {}  # sheet -> list of ranges holding PASS/FAIL


def put(ws, addr, v, kind=None, fmt=None, bold=False, wrap=False, align=None, border=True, color=None):
    c = ws[addr]
    c.value = v
    if kind is None:
        if isinstance(v, str) and v.startswith("="):
            kind = "link" if LINK_RE.match(v) else "calc"
        else:
            kind = "text"
    col = {"input": "0000FF", "calc": "000000", "link": "008000", "text": "000000"}[kind]
    if color:
        col = color
    c.font = Font(name=FN, size=10, bold=bold, color=col)
    if kind == "input":
        c.fill = INP_FILL
    if fmt:
        c.number_format = fmt
    c.alignment = Alignment(wrap_text=wrap, vertical="center", horizontal=align)
    if border:
        c.border = BORDER
    return c


def title(ws, text, sub=None):
    ws["A1"].value = text
    ws["A1"].font = Font(name=FN, size=14, bold=True, color="1F3864")
    if sub:
        ws["A2"].value = sub
        ws["A2"].font = Font(name=FN, size=9, italic=True, color="595959")


def hdr(ws, row, headers, start_col=1, height=42):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = Font(name=FN, size=10, bold=True, color="FFFFFF")
        c.fill = HDR_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = BORDER
    ws.row_dimensions[row].height = height


def sec(ws, row, text, ncols):
    for i in range(1, ncols + 1):
        c = ws.cell(row=row, column=i)
        c.fill = SEC_FILL
        c.border = BORDER
    ws.cell(row=row, column=1, value=text).font = Font(name=FN, size=10, bold=True, color="1F3864")


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def checks(ws, rng):
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"PASS"'], fill=PASS_FILL))
    ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"FAIL"'], fill=FAIL_FILL))
    CHECK_RANGES.setdefault(ws.title, []).append(rng)


# =====================================================================
# DESIGN BASIS
# =====================================================================
ws = S["Design_Basis"]
title(ws, "Design Basis and Assumptions",
      "Blue on yellow = input / assumption (edit these).  Black = formula.  Green = link to another sheet.  "
      "Every value marked ASSUMED is a typical figure chosen for this portfolio design, not a measured or utility-issued value.")
hdr(ws, 4, ["Parameter", "Value", "Unit", "Basis / note"], height=22)

DBROWS = [
    ("sec", "System data"),
    ("f", "Nominal frequency", 50, "Hz", "Indian grid standard", "0"),
    ("V_hv", "HV system voltage (L-L)", 33, "kV", "", "0.0"),
    ("V_mv", "MV system voltage (L-L)", 11, "kV", "", "0.0"),
    ("V_lv", "LV system voltage (L-L)", 0.415, "kV", "415 V used for fault level (no-load 433 V ignored)", "0.000"),
    ("S_src", "Grid fault level at 33 kV incomer", 500, "MVA", "ASSUMED. Replace with the utility-declared fault level", "0"),
    ("sec", "Power transformer T1 (33/11 kV)"),
    ("S_ptr", "Rating", 10, "MVA", "ASSUMED, ONAN", "0.0"),
    ("Z_ptr", "Impedance", 8, "%", "ASSUMED, typical for 10 MVA 33/11 kV", "0.0"),
    ("oltc", "OLTC range (plus/minus)", 10, "%", "ASSUMED, used for differential slope check", "0"),
    ("vg", "Vector group", "Dyn11", "", "Delta HV, star LV with neutral through NER", None),
    ("ner_i", "11 kV earth fault current limited by NER", 300, "A", "ASSUMED typical NER value", "0"),
    ("sec", "Loads"),
    ("n_fdr", "Number of 11 kV outgoing feeders", 4, "nos", "ASSUMED", "0"),
    ("S_fdr", "Maximum load per 11 kV feeder", 2.0, "MVA", "ASSUMED", "0.0"),
    ("S_str", "Station transformer rating (11/0.415 kV)", 250, "kVA", "ASSUMED", "0"),
    ("Z_str", "Station transformer impedance", 4.5, "%", "ASSUMED typical", "0.0"),
    ("sec", "LV system"),
    ("acb_in", "LV incomer ACB frame rating", 400, "A", "ASSUMED, selected above station Tx full-load current", "0"),
    ("mccb_in", "Largest LV outgoing MCCB rating", 160, "A", "ASSUMED", "0"),
    ("tsd", "ACB short-time delay (tsd) and ground-fault delay (tg)", 0.2, "s", "Selectivity above MCCB clearing time", "0.00"),
    ("tr", "ACB long-time delay tr (at 6 x Ir)", 12, "s", "Typical trip unit setting", "0"),
    ("isd_mult", "ACB short-time pickup Isd", 5, "x Ir", "Typical 4 to 8 x Ir", "0"),
    ("ig_ratio", "ACB ground-fault pickup Ig", 0.4, "x In", "Typical 0.2 to 1.0 x In", "0.00"),
    ("mccb_im", "MCCB instantaneous pickup Im", 10, "x In", "Typical 5 to 10 x In", "0"),
    ("mccb_t", "MCCB clearing time (instantaneous)", 0.02, "s", "Typical, confirm from manufacturer curves", "0.000"),
    ("sec", "CT / PT data"),
    ("I_sec", "CT secondary rated current", 1, "A", "1 A chosen to reduce lead burden", "0"),
    ("Rct", "CT secondary winding resistance Rct", 3.0, "ohm", "ASSUMED typical for 1 A CT, confirm with manufacturer", "0.00"),
    ("Llead", "CT lead length (one way)", 30, "m", "ASSUMED panel to relay room distance", "0"),
    ("Alead", "CT lead cross-section", 2.5, "mm2", "", "0.0"),
    ("rho", "Copper resistivity at 75 C", 0.021, "ohm.mm2/m", "", "0.0000"),
    ("R_lead", "CT lead loop resistance", "=2*B{Llead}*B{rho}/B{Alead}", "ohm", "Formula: 2 x L x rho / A", "0.000"),
    ("R_relay", "Relay CT-input burden", 0.1, "ohm", "ASSUMED numerical relay, about 0.1 VA at 1 A", "0.00"),
    ("meter_va", "Energy meter CT-circuit burden", 0.5, "VA", "ASSUMED static meter", "0.0"),
    ("ctfac", "CT selection factor (primary >= factor x rated current)", 1.0, "", "Next standard ratio at or above rated current", "0.00"),
    ("ALF_rated", "Rated accuracy limit factor of 5P protection CTs", 20, "", "5P20", "0"),
    ("ALF_cap", "ALF dimensioning cap", 20, "", "IDMT curves are flat above about 20 x pickup", "0"),
    ("k_diff", "Vk safety factor for differential CT cores", 2.0, "", "Simplified stability margin", "0.0"),
    ("pt_meter_va", "PT burden per energy meter", 1.0, "VA/phase", "ASSUMED", "0.0"),
    ("pt_relay_va", "PT burden per relay voltage input", 0.5, "VA/phase", "ASSUMED", "0.0"),
    ("sec", "Relay setting rules"),
    ("margin", "Time grading margin", 0.3, "s", "Typical for numerical relays with CB opening time", "0.00"),
    ("k", "IDMT curve constant k (IEC Standard Inverse)", 0.14, "", "IEC 60255", "0.00"),
    ("alpha", "IDMT curve exponent alpha", 0.02, "", "IEC 60255", "0.00"),
    ("tms_step", "TMS rounding step", 0.025, "", "", "0.000"),
    ("ps_step", "Plug setting rounding step", 0.05, "", "", "0.00"),
    ("inrush", "Transformer inrush multiple", 12, "x FL", "Typical 8 to 12 x full-load current", "0"),
    ("fdr_mult", "Feeder pickup multiple", 1.25, "x FL", "", "0.00"),
    ("inc_mult", "Incomer pickup multiple", 1.2, "x FL", "", "0.00"),
    ("str_mult", "Station Tx feeder pickup multiple", 1.5, "x FL", "Allows for inrush", "0.00"),
    ("ef_fdr", "11 kV feeder 51N pickup", 20, "% of NER current", "", "0"),
    ("ef_inc", "11 kV incomer 51N pickup", 30, "% of NER current", "", "0"),
    ("ef_ner", "NER 51G pickup", 50, "% of NER current", "", "0"),
    ("ef_hv", "33 kV 51N pickup", 20, "% of CT primary", "", "0"),
    ("fdr_inst", "11 kV feeder instantaneous pickup", 10, "x FL", "Verify against remote-end fault level (cable data out of scope)", "0"),
    ("inst_margin", "Instantaneous margin over reflected downstream fault", 1.3, "", "", "0.00"),
    ("tms_fdr", "11 kV feeder 51 TMS (selected)", 0.10, "", "Start of the grading chain", "0.000"),
    ("tms_fdr_ef", "11 kV feeder 51N TMS (selected)", 0.05, "", "Start of the earth-fault grading chain", "0.000"),
    ("tms_hv_ef", "33 kV 51N TMS (selected)", 0.10, "", "No downstream residual current to grade against", "0.000"),
    ("cbct", "Core-balance CT primary for 11 kV feeder 51N", 50, "A", "50/1 A CBCT", "0"),
    ("sec", "Transformer differential (87T) and REF (64R)"),
    ("is1", "87T minimum pickup Is1", 0.2, "pu", "", "0.00"),
    ("slope1", "87T slope 1", 25, "%", "", "0"),
    ("slope2", "87T slope 2", 50, "%", "", "0"),
    ("bp", "87T slope breakpoint", 2.0, "pu", "", "0.0"),
    ("ct_err", "CT error allowance (87T)", 5, "%", "5P class composite error", "0"),
    ("diff_margin", "Additional margin (87T)", 5, "%", "", "0"),
    ("hs_factor", "87T unrestrained high-set factor over through-fault", 1.2, "", "", "0.00"),
    ("ref_is", "REF relay current setting Is", 0.1, "A", "", "0.00"),
    ("ref_im", "CT magnetising current at stability voltage (per CT)", 0.01, "A", "ASSUMED, from CT excitation curve", "0.000"),
    ("ref_cov", "REF maximum acceptable coverage of NER current", 50, "%", "Primary operating current should not exceed this share of NER current", "0"),
]
DBR = {}
r = 5
for e in DBROWS:
    if e[0] == "sec":
        r += 1
        continue
    DBR[e[0]] = r
    r += 1
# rebuild with correct row accounting (section rows consume one row each)
DBR = {}
r = 5
for e in DBROWS:
    if e[0] == "sec":
        sec(ws, r, e[1], 4)
        r += 1
        continue
    key, label, val, unit, note, fmt = e
    DBR[key] = r
    r += 1
r = 5
for e in DBROWS:
    if e[0] == "sec":
        r += 1
        continue
    key, label, val, unit, note, fmt = e
    put(ws, f"A{r}", label, wrap=True)
    if isinstance(val, str) and val.startswith("="):
        put(ws, f"B{r}", val.format(**DBR), fmt=fmt)
    elif isinstance(val, str):
        put(ws, f"B{r}", val, kind="input")
    else:
        put(ws, f"B{r}", val, kind="input", fmt=fmt)
    put(ws, f"C{r}", unit)
    put(ws, f"D{r}", note, wrap=True)
    r += 1
DB = {k: f"Design_Basis!$B${v}" for k, v in DBR.items()}

# Standard lists
hdr(ws, 4, ["CT primary (A)", "CT / PT burden for CT (VA)", "PT burden (VA)", "MV breaker Isc (kA)", "LV breaker Isc (kA)"],
    start_col=6, height=22)
LISTS = {
    "F": [10, 15, 20, 25, 30, 40, 50, 60, 75, 100, 150, 200, 250, 300, 400, 500, 600, 750, 800, 1000, 1200, 1500, 1600, 2000],
    "G": [2.5, 5, 10, 15, 30],
    "H": [10, 15, 25, 50, 100],
    "I": [16, 20, 25, 31.5, 40],
    "J": [10, 16, 25, 36, 50, 65],
}
for col, vals in LISTS.items():
    for i, v in enumerate(vals):
        put(ws, f"{col}{5 + i}", v, kind="input")
L_CT = f"Design_Basis!$F$5:$F${4 + len(LISTS['F'])}"
L_BURD = f"Design_Basis!$G$5:$G${4 + len(LISTS['G'])}"
L_PT = f"Design_Basis!$H$5:$H${4 + len(LISTS['H'])}"
L_MV = f"Design_Basis!$I$5:$I${4 + len(LISTS['I'])}"
L_LV = f"Design_Basis!$J$5:$J${4 + len(LISTS['J'])}"
ws["F31"].value = "Standard value lists: preferred CT ratios (IS 2705 / IEC 61869 series), burdens and breaker ratings. Confirm availability with manufacturers."
ws["F31"].font = Font(name=FN, size=9, italic=True, color="595959")
widths(ws, [52, 14, 18, 62, 3, 16, 18, 14, 18, 18])
ws.freeze_panes = "A5"


def std_next(lst, x):
    return f"INDEX({lst},COUNTIF({lst},\"<\"&{x})+1)"


# =====================================================================
# FAULT LEVEL
# =====================================================================
ws = S["Fault_Level"]
title(ws, "Fault Level Calculation (balanced three-phase, per-unit method)",
      "Simplified: grid modelled as an ideal source behind a given fault MVA; cable impedance, motor contribution and DC offset ignored. Results are conservative-high for breaker duty.")
hdr(ws, 3, ["Parameter", "Value", "Unit", "Basis"], height=22)
put(ws, "A4", "Base MVA")
put(ws, "B4", f"={DB['S_ptr']}", fmt="0.00")
put(ws, "C4", "MVA"); put(ws, "D4", "Equal to power transformer rating")
put(ws, "A5", "Source impedance Zs")
put(ws, "B5", f"=B4/{DB['S_src']}", fmt="0.0000"); put(ws, "C5", "pu"); put(ws, "D5", "Base MVA / grid fault MVA")
put(ws, "A6", "Power transformer impedance Zt")
put(ws, "B6", f"={DB['Z_ptr']}/100*B4/{DB['S_ptr']}", fmt="0.0000"); put(ws, "C6", "pu"); put(ws, "D6", "%Z converted to base")
put(ws, "A7", "Station transformer impedance Zst")
put(ws, "B7", f"={DB['Z_str']}/100*B4/({DB['S_str']}/1000)", fmt="0.0000"); put(ws, "C7", "pu"); put(ws, "D7", "%Z converted to base")

hdr(ws, 9, ["Bus", "Voltage (kV)", "Total Z (pu)", "Fault level (MVA)", "Isc 3-ph (kA)", "Isc 3-ph (A)",
            "Minimum standard breaker rating (kA)", "Remarks"], height=42)
put(ws, "A10", "33 kV bus"); put(ws, "B10", f"={DB['V_hv']}", fmt="0.0"); put(ws, "C10", "=B5", fmt="0.0000")
put(ws, "A11", "11 kV bus"); put(ws, "B11", f"={DB['V_mv']}", fmt="0.0"); put(ws, "C11", "=B5+B6", fmt="0.0000")
put(ws, "A12", "415 V LV bus"); put(ws, "B12", f"={DB['V_lv']}", fmt="0.000"); put(ws, "C12", "=B5+B6+B7", fmt="0.0000")
for rr in (10, 11, 12):
    put(ws, f"D{rr}", f"=$B$4/C{rr}", fmt="0.0")
    put(ws, f"E{rr}", f"=D{rr}/(SQRT(3)*B{rr})", fmt="0.00")
    put(ws, f"F{rr}", f"=E{rr}*1000", fmt="#,##0")
put(ws, "G10", f"={std_next(L_MV, 'E10')}", fmt="0.0")
put(ws, "G11", f"={std_next(L_MV, 'E11')}", fmt="0.0")
put(ws, "G12", f"={std_next(L_LV, 'E12')}", fmt="0.0")
put(ws, "H10", "Utility practice often specifies 25 or 31.5 kA; use the higher figure if specified", wrap=True)
put(ws, "H11", "As above", wrap=True)
put(ws, "H12", "ACB and MCCB breaking capacity must be at least this value", wrap=True)

hdr(ws, 14, ["Derived current", "Value", "Unit", "Basis"], height=22)
rows = [
    (15, "T1 full-load current, 33 kV side", f"={DB['S_ptr']}*1000/(SQRT(3)*{DB['V_hv']})", "A", "S / (sqrt3 x V)", "0.0"),
    (16, "T1 full-load current, 11 kV side", f"={DB['S_ptr']}*1000/(SQRT(3)*{DB['V_mv']})", "A", "", "0.0"),
    (17, "11 kV feeder full-load current", f"={DB['S_fdr']}*1000/(SQRT(3)*{DB['V_mv']})", "A", "", "0.0"),
    (18, "Station Tx full-load current, 11 kV side", f"={DB['S_str']}/(SQRT(3)*{DB['V_mv']})", "A", "", "0.00"),
    (19, "Station Tx full-load current, LV side", f"={DB['S_str']}/(SQRT(3)*{DB['V_lv']})", "A", "", "0.0"),
    (20, "11 kV bus fault reflected to 33 kV line current", f"=F11*{DB['V_mv']}/{DB['V_hv']}", "A", "Ratio of line voltages", "0.0"),
    (21, "415 V bus fault reflected to 11 kV line current", f"=F12*{DB['V_lv']}/{DB['V_mv']}", "A", "Ratio of line voltages", "0.0"),
    (22, "11 kV earth fault reflected to 33 kV line current", f"={DB['ner_i']}/(SQRT(3)*{DB['V_hv']}/{DB['V_mv']})", "A",
     "Delta winding: each phase carries it, but residual (zero-sequence) current at 33 kV is zero, so 33 kV 51N cannot see 11 kV earth faults", "0.0"),
    (23, "Through-fault current for 87T (11 kV bus fault)", "=F11/B16", "pu", "Relative to T1 rating", "0.00"),
    (24, "Fault at 33 kV terminals of T1", "=F10/B15", "pu", "Relative to T1 rating (internal fault for 87T)", "0.00"),
    (25, "33 kV earth fault current (assumed)", "=F10", "A", "ASSUMED equal to the three-phase level (effectively earthed 33 kV grid)", "#,##0"),
]
for rr, lab, f, u, note, fmt in rows:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", f, fmt=fmt); put(ws, f"C{rr}", u); put(ws, f"D{rr}", note, wrap=True)
widths(ws, [48, 14, 14, 18, 14, 14, 22, 60])
FL = {"I_FL33": "Fault_Level!$B$15", "I_FL11": "Fault_Level!$B$16", "I_FLfdr": "Fault_Level!$B$17",
      "I_FLstr11": "Fault_Level!$B$18", "I_FLstrLV": "Fault_Level!$B$19", "I11at33": "Fault_Level!$B$20",
      "ILVat11": "Fault_Level!$B$21", "IEFat33": "Fault_Level!$B$22", "thru_pu": "Fault_Level!$B$23",
      "hv_pu": "Fault_Level!$B$24", "EF33": "Fault_Level!$B$25",
      "Isc33": "Fault_Level!$F$10", "Isc11": "Fault_Level!$F$11", "IscLV": "Fault_Level!$F$12",
      "IscLVkA": "Fault_Level!$E$12", "IcuLV": "Fault_Level!$G$12"}

# =====================================================================
# CT SIZING
# =====================================================================
ws = S["CT_Sizing"]
title(ws, "Current Transformer Sizing",
      "Ratio = next standard primary at or above (factor x rated current). 5P20 cores are checked on accuracy limit factor; PS cores on knee-point voltage; metering cores on burden.")
put(ws, "A4", "Table A: Overcurrent and earth fault cores (5P20)", border=False, bold=True)
hdrA = ["Tag", "Location / duty", "kV", "Rated current (A)", "Selection factor", "Min primary (A)", "Selected primary (A)", "Secondary (A)",
        "Ratio", "Max fault (A)", "Fault multiple (x primary)", "Required ALF", "External burden (ohm)", "Rated burden needed (VA)",
        "Rated burden selected (VA)", "ALF available", "Check", "Specification"]
hdr(ws, 5, hdrA)
A_rows = [
    (6, "CT-1", "33 kV incomer: 50/51, 50N/51N", f"={DB['V_hv']}", f"={FL['I_FL33']}", f"={FL['Isc33']}"),
    (7, "CT-3", "11 kV incomer: 50/51, 50N/51N", f"={DB['V_mv']}", f"={FL['I_FL11']}", f"={FL['Isc11']}"),
    (8, "CT-5", "11 kV feeder (each): 50/51", f"={DB['V_mv']}", f"={FL['I_FLfdr']}", f"={FL['Isc11']}"),
    (9, "CT-6", "11 kV station Tx feeder: 50/51", f"={DB['V_mv']}", f"={FL['I_FLstr11']}", f"={FL['Isc11']}"),
    (10, "CT-9", "11 kV feeder core-balance CT: 50N/51N", f"={DB['V_mv']}", "n/a", f"={DB['ner_i']}"),
]
for rr, tag, loc, kv, irated, imax in A_rows:
    put(ws, f"A{rr}", tag, bold=True); put(ws, f"B{rr}", loc, wrap=True)
    put(ws, f"C{rr}", kv, fmt="0.0")
    if rr == 10:
        put(ws, f"D{rr}", "n/a", align="center"); put(ws, f"E{rr}", "n/a", align="center"); put(ws, f"F{rr}", "n/a", align="center")
        put(ws, f"G{rr}", f"={DB['cbct']}", fmt="0")
    else:
        put(ws, f"D{rr}", irated, fmt="0.0")
        put(ws, f"E{rr}", f"={DB['ctfac']}", fmt="0.00")
        put(ws, f"F{rr}", f"=D{rr}*E{rr}", fmt="0.0")
        put(ws, f"G{rr}", f"={std_next(L_CT, f'F{rr}')}", fmt="0")
    put(ws, f"H{rr}", f"={DB['I_sec']}", fmt="0")
    put(ws, f"I{rr}", f'=TEXT(G{rr},"0")&"/"&TEXT(H{rr},"0")&" A"', align="center")
    put(ws, f"J{rr}", imax, fmt="#,##0")
    put(ws, f"K{rr}", f"=J{rr}/G{rr}", fmt="0.0")
    put(ws, f"L{rr}", f"=MIN(K{rr},{DB['ALF_cap']})", fmt="0.0")
    put(ws, f"M{rr}", f"={DB['R_lead']}+{DB['R_relay']}", fmt="0.000")
    put(ws, f"N{rr}", f"=MAX(0,L{rr}/{DB['ALF_rated']}*({DB['Rct']}+M{rr})-{DB['Rct']})*H{rr}^2", fmt="0.00")
    put(ws, f"O{rr}", f"={std_next(L_BURD, f'N{rr}')}", fmt="0.0")
    put(ws, f"P{rr}", f"={DB['ALF_rated']}*({DB['Rct']}+O{rr}/H{rr}^2)/({DB['Rct']}+M{rr})", fmt="0.0")
    put(ws, f"Q{rr}", f'=IF(P{rr}>=L{rr},"PASS","FAIL")', align="center")
    put(ws, f"R{rr}", f'="5P"&TEXT({DB["ALF_rated"]},"0")&", "&TEXT(O{rr},"0.0")&" VA, Rct max "&TEXT({DB["Rct"]},"0.0")&" ohm"', wrap=True)
put(ws, "E9", 2.0, kind="input", fmt="0.00")
checks(ws, "Q6:Q10")

put(ws, "A13", "Table B: Differential and REF cores (class PS)", border=False, bold=True)
hdrB = ["Tag", "Location / duty", "kV", "Rated current (A)", "Selection factor", "Min primary (A)", "Selected primary (A)", "Secondary (A)",
        "Ratio", "Through-fault current (A)", "Secondary through-fault (A)", "Rct (ohm)", "Lead loop (ohm)", "Relay (ohm)",
        "Vk factor K", "Vk required (V)", "Specified Vk min (V)", "Remarks"]
hdr(ws, 14, hdrB)
# Relay_Settings REF cell for Vs defined below (B49)
VS = "Relay_Settings!$B$49"
B_rows = [
    (15, "CT-2", "T1 33 kV side: 87T", f"={DB['V_hv']}", f"={FL['I_FL33']}", f"={FL['I11at33']}", "diff"),
    (16, "CT-4", "T1 11 kV side (incomer panel): 87T", f"={DB['V_mv']}", f"={FL['I_FL11']}", f"={FL['Isc11']}", "diff"),
    (17, "CT-4R", "T1 11 kV side (incomer panel): 64R REF phase CTs", f"={DB['V_mv']}", f"={FL['I_FL11']}", f"={FL['Isc11']}", "ref"),
    (18, "CT-7", "T1 neutral (NER): 64R REF and 51G", f"={DB['V_mv']}", f"={DB['ner_i']}", f"={FL['Isc11']}", "ref"),
]
for rr, tag, loc, kv, irated, imax, kind in B_rows:
    put(ws, f"A{rr}", tag, bold=True); put(ws, f"B{rr}", loc, wrap=True)
    put(ws, f"C{rr}", kv, fmt="0.0"); put(ws, f"D{rr}", irated, fmt="0.0")
    if rr in (17, 18):
        put(ws, f"E{rr}", "matched", align="center"); put(ws, f"F{rr}", "matched", align="center")
        put(ws, f"G{rr}", "=G16", fmt="0")
    else:
        put(ws, f"E{rr}", f"={DB['ctfac']}", fmt="0.00")
        put(ws, f"F{rr}", f"=D{rr}*E{rr}", fmt="0.0")
        put(ws, f"G{rr}", f"={std_next(L_CT, f'F{rr}')}", fmt="0")
    put(ws, f"H{rr}", f"={DB['I_sec']}", fmt="0")
    put(ws, f"I{rr}", f'=TEXT(G{rr},"0")&"/"&TEXT(H{rr},"0")&" A"', align="center")
    put(ws, f"J{rr}", imax, fmt="#,##0")
    put(ws, f"K{rr}", f"=J{rr}/G{rr}*H{rr}", fmt="0.00")
    put(ws, f"L{rr}", f"={DB['Rct']}", fmt="0.00")
    put(ws, f"M{rr}", f"={DB['R_lead']}", fmt="0.000")
    put(ws, f"N{rr}", f"={DB['R_relay']}", fmt="0.00")
    if kind == "diff":
        put(ws, f"O{rr}", f"={DB['k_diff']}", fmt="0.0")
        put(ws, f"P{rr}", f"=O{rr}*K{rr}*(L{rr}+M{rr}+N{rr})", fmt="0.0")
        put(ws, f"R{rr}", "Dedicated PS core. Vk from simplified stability margin", wrap=True)
    else:
        put(ws, f"O{rr}", "2 x Vs", align="center")
        put(ws, f"P{rr}", f"=2*{VS}", fmt="0.0")
        put(ws, f"R{rr}", "High-impedance REF: ratio must match phase CTs; Vk at least 2 x stability voltage (Relay_Settings)", wrap=True)
    put(ws, f"Q{rr}", f"=ROUNDUP(ROUND(P{rr}/10,6),0)*10", fmt="0")

MET_LINK = {23: 6, 24: 7, 25: 8, 26: 9}
put(ws, "A21", "Table C: Metering cores", border=False, bold=True)
hdrC = ["Tag", "Location", "Class", "kV", "Rated current (A)", "Selection factor", "Min primary (A)", "Selected primary (A)", "Secondary (A)",
        "Ratio", "Meter burden (VA)", "Lead loop (ohm)", "Lead burden (VA)", "Total burden (VA)", "Rated burden selected (VA)",
        "Loading (%)", "Check", "Remarks"]
hdr(ws, 22, hdrC)
C_rows = [
    (23, "MCT-1", "33 kV incomer (revenue main and check)", "0.2S", f"={DB['V_hv']}", f"={FL['I_FL33']}"),
    (24, "MCT-2", "11 kV incomer", "0.5S", f"={DB['V_mv']}", f"={FL['I_FL11']}"),
    (25, "MCT-3", "11 kV feeders (each)", "0.5S", f"={DB['V_mv']}", f"={FL['I_FLfdr']}"),
    (26, "MCT-4", "11 kV station Tx feeder", "0.5S", f"={DB['V_mv']}", f"={FL['I_FLstr11']}"),
    (27, "MCT-5", "LV incomer (415 V, CT-operated)", "0.5S", f"={DB['V_lv']}", f"={FL['I_FLstrLV']}"),
]
for rr, tag, loc, cls, kv, irated in C_rows:
    put(ws, f"A{rr}", tag, bold=True); put(ws, f"B{rr}", loc, wrap=True); put(ws, f"C{rr}", cls, align="center")
    put(ws, f"D{rr}", kv, fmt="0.000"); put(ws, f"E{rr}", irated, fmt="0.0")
    put(ws, f"F{rr}", f"={DB['ctfac']}", fmt="0.00"); put(ws, f"G{rr}", f"=E{rr}*F{rr}", fmt="0.0")
    if rr in MET_LINK:
        put(ws, f"H{rr}", f"=G{MET_LINK[rr]}", fmt="0")
    else:
        put(ws, f"H{rr}", f"={std_next(L_CT, f'G{rr}')}", fmt="0")
    put(ws, f"I{rr}", f"={DB['I_sec']}", fmt="0")
    put(ws, f"J{rr}", f'=TEXT(H{rr},"0")&"/"&TEXT(I{rr},"0")&" A"', align="center")
    put(ws, f"K{rr}", f"={DB['meter_va']}", fmt="0.00")
    put(ws, f"L{rr}", f"={DB['R_lead']}", fmt="0.000")
    put(ws, f"M{rr}", f"=L{rr}*I{rr}^2", fmt="0.00")
    put(ws, f"N{rr}", f"=K{rr}+M{rr}", fmt="0.00")
    put(ws, f"O{rr}", f"={std_next(L_BURD, f'N{rr}')}", fmt="0.0")
    put(ws, f"P{rr}", f"=N{rr}/O{rr}*100", fmt="0")
    put(ws, f"Q{rr}", f'=IF(P{rr}<=100,"PASS","FAIL")', align="center")
    put(ws, f"R{rr}", "Same primary ratio as the protection CT of the bay (multi-core CT). Accuracy guaranteed 25 to 100 % of rated burden", wrap=True)
checks(ws, "Q23:Q27")
notes = [
    "Notes",
    "1. 5P20 check: ALF available = ALF rated x (Rct + Rb rated) / (Rct + Rb actual). It must be at least the required ALF (fault multiple, capped).",
    "2. For small feeders the fault multiple is very high, so the CT will saturate at maximum fault. The ALF cap assumes the relay still operates correctly on its flat IDMT / instantaneous region. Verify with relay manufacturer data.",
    "3. PS-class cores: Vk required = K x secondary through-fault current x (Rct + lead + relay). Simplified, no X/R transient factor.",
    "4. CT-6 selection factor is raised to 2.0 (input) so that the station Tx feeder I>> stays within the 20 x ALF of the CT. A 15/1 A ratio would saturate at the I>> pickup.",
    "5. Ratio selection uses preferred values from the Design_Basis list. Confirm that the selected ratio is available at the required class and burden.",
]
for i, t in enumerate(notes):
    c = ws.cell(row=30 + i, column=1, value=t)
    c.font = Font(name=FN, size=9, bold=(i == 0), color="404040")
widths(ws, [9, 38, 9, 11, 10, 11, 11, 10, 11, 12, 12, 10, 11, 11, 12, 11, 10, 44])
ws.freeze_panes = "C4"

# =====================================================================
# PT SELECTION
# =====================================================================
ws = S["PT_Selection"]
title(ws, "Voltage Transformer Selection",
      "Star-connected PTs on each bus. Burden = meters x VA + relays x VA per phase. Accuracy is guaranteed from 25 to 100 % of rated burden; add dummy burden or choose a lower rating if loading is below 25 %.")
hdr(ws, 4, ["Tag", "Winding duty", "Class", "Primary (kV L-L)", "Secondary (V L-L)", "Ratio", "No. of meters", "No. of relay inputs",
            "Connected burden (VA/phase)", "Rated burden selected (VA)", "Loading (%)", "Check", "Remarks"])
pt_rows = [
    (5, "PT-1 W1", "33 kV bus: metering (main and check meters)", "0.2", f"={DB['V_hv']}", 110, 2, 0, "ratio"),
    (6, "PT-1 W2", "33 kV bus: protection / measurement", "3P", f"={DB['V_hv']}", 110, 0, 1, "ratio"),
    (7, "PT-2 W1", "11 kV bus: metering (incomer, feeders, station Tx)", "0.5", f"={DB['V_mv']}", 110, f"=1+{DB['n_fdr']}+1", 0, "ratio"),
    (8, "PT-2 W2", "11 kV bus: protection / measurement", "3P", f"={DB['V_mv']}", 110, 0, 2, "ratio"),
    (9, "PT-2 W3", "11 kV bus: residual (open delta) for 59N", "6P", f"={DB['V_mv']}", 110, 0, 1, "resid"),
]
for rr, tag, duty, cls, kv, sv, nm, nr, kind in pt_rows:
    put(ws, f"A{rr}", tag, bold=True); put(ws, f"B{rr}", duty, wrap=True); put(ws, f"C{rr}", cls, align="center")
    put(ws, f"D{rr}", kv, fmt="0.0"); put(ws, f"E{rr}", sv, kind="input", fmt="0")
    div = "3" if kind == "resid" else "SQRT(3)"
    put(ws, f"F{rr}", f'=TEXT(D{rr}*1000,"0")&"/"&"√3 : "&TEXT(E{rr},"0")&"/{ "3" if kind == "resid" else "√3"} V"', wrap=True)
    put(ws, f"G{rr}", nm, kind="input" if not (isinstance(nm, str)) else None, fmt="0")
    put(ws, f"H{rr}", nr, kind="input", fmt="0")
    put(ws, f"I{rr}", f"=G{rr}*{DB['pt_meter_va']}+H{rr}*{DB['pt_relay_va']}", fmt="0.0")
    put(ws, f"J{rr}", f"={std_next(L_PT, f'I{rr}')}", fmt="0")
    put(ws, f"K{rr}", f"=I{rr}/J{rr}*100", fmt="0")
    put(ws, f"L{rr}", f'=IF(K{rr}<=100,"PASS","FAIL")', align="center")
    put(ws, f"M{rr}", "Voltage factor 1.2 continuous, 1.9 for 30 s (NER-earthed system)" if kind == "resid" or rr in (7, 8) else "Voltage factor 1.2 continuous, 1.5 for 30 s (effectively earthed)", wrap=True)
checks(ws, "L5:L9")
put(ws, "A12", "Notes", border=False, bold=True)
for i, t in enumerate([
    "1. Standards: IS 3156 (voltage transformers) / IEC 61869-3. Verify the clauses before quoting them in a formal document.",
    "2. Residual winding (open delta) feeds the 59N neutral voltage displacement relay. Its time delay must exceed the 51N grading chain.",
    "3. LV metering is CT-operated with direct voltage connection; no LV PT is used.",
]):
    ws.cell(row=13 + i, column=1, value=t).font = Font(name=FN, size=9, color="404040")
widths(ws, [10, 44, 8, 12, 12, 24, 10, 12, 16, 16, 11, 10, 44])
ws.freeze_panes = "C5"

# =====================================================================
# RELAY SETTINGS
# =====================================================================
ws = S["Relay_Settings"]
title(ws, "Relay Settings (IEC Standard Inverse, numerical relays)",
      "t = TMS x k / ((I / Ipickup)^alpha - 1).  Upstream TMS values are calculated from downstream operating time plus the grading margin and rounded up to the TMS step.")
CT = {"CT1": "CT_Sizing!$G$6", "CT3": "CT_Sizing!$G$7", "CT5": "CT_Sizing!$G$8", "CT6": "CT_Sizing!$G$9", "CT9": "CT_Sizing!$G$10",
      "CT2": "CT_Sizing!$G$15", "CT4": "CT_Sizing!$G$16", "CT4R": "CT_Sizing!$G$17", "CT7": "CT_Sizing!$G$18"}
colsRS = ["ID", "Function / location", "CT primary (A)", "Rated current (A)", "Pickup multiple", "Required pickup (A)", "Plug setting (x CT primary)",
          "Actual pickup (A)", "Grading fault current (A)", "PSM", "Curve factor k/(PSM^a-1)", "Downstream max time (s)", "Required time (s)",
          "TMS selected", "Operating time (s)", "Instantaneous I>> (A)", "I>> / CT primary", "I>> above inrush", "Remarks", "I>> within CT ALF"]
put(ws, "A4", "A. Phase overcurrent (50/51)", border=False, bold=True)
hdr(ws, 5, colsRS)
k, al, mg, ps, ts = DB["k"], DB["alpha"], DB["margin"], DB["ps_step"], DB["tms_step"]


def idmt_row(rr, rid, func, ct, rated, mult, ifault, down, tms, inst, remarks, inrush_ref=None):
    put(ws, f"A{rr}", rid, bold=True); put(ws, f"B{rr}", func, wrap=True)
    put(ws, f"C{rr}", f"={ct}", fmt="0")
    put(ws, f"D{rr}", rated, fmt="0.0")
    put(ws, f"E{rr}", mult, fmt="0.00")
    put(ws, f"F{rr}", f"=D{rr}*E{rr}", fmt="0.0")
    put(ws, f"G{rr}", f"=CEILING(ROUND(F{rr}/C{rr},6),{ps})", fmt="0.00")
    put(ws, f"H{rr}", f"=G{rr}*C{rr}", fmt="0.0")
    put(ws, f"I{rr}", ifault, fmt="#,##0.0")
    put(ws, f"J{rr}", f"=I{rr}/H{rr}", fmt="0.00")
    put(ws, f"K{rr}", f"={k}/(J{rr}^{al}-1)", fmt="0.000")
    if down is None:
        put(ws, f"L{rr}", "n/a", align="center"); put(ws, f"M{rr}", "n/a", align="center")
        put(ws, f"N{rr}", tms, fmt="0.000")
    else:
        put(ws, f"L{rr}", down, fmt="0.000")
        put(ws, f"M{rr}", f"=L{rr}+{mg}", fmt="0.000")
        put(ws, f"N{rr}", f"=MAX({ts},CEILING(ROUND(M{rr}/K{rr},6),{ts}))", fmt="0.000")
    put(ws, f"O{rr}", f"=N{rr}*K{rr}", fmt="0.000")
    if inst is None:
        put(ws, f"P{rr}", "Disabled", align="center"); put(ws, f"Q{rr}", "n/a", align="center"); put(ws, f"R{rr}", "n/a", align="center")
    else:
        put(ws, f"P{rr}", inst, fmt="#,##0")
        put(ws, f"Q{rr}", f"=P{rr}/C{rr}", fmt="0.0")
        if inrush_ref:
            put(ws, f"R{rr}", f'=IF(P{rr}>{DB["inrush"]}*{inrush_ref},"PASS","FAIL")', align="center")
        else:
            put(ws, f"R{rr}", "n/a", align="center")
    put(ws, f"S{rr}", remarks, wrap=True)
    if inst is None:
        put(ws, f"T{rr}", "n/a", align="center")
    else:
        put(ws, f"T{rr}", f'=IF(Q{rr}<={DB["ALF_cap"]},"PASS","FAIL")', align="center")


# time at Isc11 for station feeder relay (R-S): TMS x k / ((Isc11/H7)^alpha - 1)
T_S_BUS = f"N7*{k}/(({FL['Isc11']}/H7)^{al}-1)"
idmt_row(6, "R-F", "11 kV feeder 51 (x4)", CT["CT5"], f"={FL['I_FLfdr']}", f"={DB['fdr_mult']}", f"={FL['Isc11']}", None,
         f"={DB['tms_fdr']}", f"=ROUNDUP({DB['fdr_inst']}*D6,0)", "Start of chain. I>> to be verified against remote-end cable fault level (out of scope).")
idmt_row(7, "R-S", "11 kV station Tx feeder 51", CT["CT6"], f"={FL['I_FLstr11']}", f"={DB['str_mult']}", f"={FL['ILVat11']}", f"={DB['tsd']}",
         None, f"=ROUNDUP({DB['inst_margin']}*I7,0)", "Graded against LV ACB tsd for a 415 V fault. I>> stays above the reflected LV fault and inrush.",
         inrush_ref="D7")
idmt_row(8, "R-I", "11 kV incomer 51", CT["CT3"], f"={FL['I_FL11']}", f"={DB['inc_mult']}", f"={FL['Isc11']}",
         f"=MAX(O6,{T_S_BUS})", None, None, "Instantaneous disabled to keep selectivity with feeders. Graded above the slower of feeder and station Tx feeder.")
idmt_row(9, "R-H", "33 kV incomer 51", CT["CT1"], f"={FL['I_FL33']}", f"={DB['inc_mult']}", f"={FL['I11at33']}", "=O8",
         None, f"=ROUNDUP({DB['inst_margin']}*I9,0)", "Graded against 11 kV incomer for an 11 kV bus fault (reflected current). I>> stays above reflected 11 kV fault and inrush.",
         inrush_ref="D9")
# TMS for R-F/R-S fix: R-F TMS input, R-S computed
ws["N6"].font = Font(name=FN, size=10, color="008000")

put(ws, "A12", "B. Earth fault (50N/51N, 51G)", border=False, bold=True)
hdr(ws, 13, colsRS)
idmt_row(14, "R-EF-F", "11 kV feeder 51N via CBCT (x5)", CT["CT9"], f"={DB['ner_i']}", f"={DB['ef_fdr']}/100", f"={DB['ner_i']}", None,
         f"={DB['tms_fdr_ef']}", None, "Start of the earth fault chain.")
idmt_row(15, "R-EF-I", "11 kV incomer 51N", CT["CT3"], f"={DB['ner_i']}", f"={DB['ef_inc']}/100", f"={DB['ner_i']}", "=O14", None, None,
         "Residual connection of CT-3.")
idmt_row(16, "R-EF-N", "NER 51G (backup)", CT["CT7"], f"={DB['ner_i']}", f"={DB['ef_ner']}/100", f"={DB['ner_i']}", "=O15", None, None,
         "Neutral CT-7. Backup for incomer 51N and for 11 kV bus earth faults.")
idmt_row(17, "R-EF-H", "33 kV 51N", CT["CT1"], f"={CT['CT1']}", f"={DB['ef_hv']}/100", f"={FL['EF33']}", None,
         f"={DB['tms_hv_ef']}", None, "Covers 33 kV side earth faults only. The delta winding blocks 11 kV earth fault residual current.")
for rr in (6, 7, 8, 9, 14, 15, 16, 17):
    pass
for rr in (7, 8, 9, 15, 16):
    ws[f"N{rr}"].fill = PatternFill("solid", fgColor="E2EFDA")
checks(ws, "R6:R9"); checks(ws, "T6:T9")

# --- C. Transformer differential
put(ws, "A19", "C. Transformer differential (87T)", border=False, bold=True)
hdr(ws, 20, ["Parameter", "Value", "Unit", "Check / note"], height=22)
dr = [
    (21, "T1 rated current, 33 kV side", f"={FL['I_FL33']}", "A", "0.0", None),
    (22, "CT-2 primary", f"={CT['CT2']}", "A", "0", None),
    (23, "Relay secondary current, HV side", "=B21/B22*CT_Sizing!$H$15", "A", "0.000", None),
    (24, "T1 rated current, 11 kV side", f"={FL['I_FL11']}", "A", "0.0", None),
    (25, "CT-4 primary", f"={CT['CT4']}", "A", "0", None),
    (26, "Relay secondary current, LV side", "=B24/B25*CT_Sizing!$H$16", "A", "0.000", None),
    (27, "CT ratio mismatch", "=ABS(B23-B26)/MAX(B23,B26)*100", "%", "0.0", '=IF(B27<=10,"PASS","FAIL")'),
    (28, "Minimum pickup Is1", f"={DB['is1']}", "pu", "0.00", None),
    (29, "Is1 equivalent, 33 kV primary", "=B28*B21", "A", "0.0", None),
    (30, "Slope 1", f"={DB['slope1']}", "%", "0", None),
    (31, "Slope 2", f"={DB['slope2']}", "%", "0", None),
    (32, "Slope breakpoint", f"={DB['bp']}", "pu", "0.0", None),
    (33, "Required minimum slope (OLTC + CT error + margin)", f"={DB['oltc']}+{DB['ct_err']}+{DB['diff_margin']}", "%", "0", '=IF(B30>=B33,"PASS","FAIL")'),
    (34, "Through-fault current (11 kV bus fault)", f"={FL['thru_pu']}", "pu", "0.00", None),
    (35, "Unrestrained high-set I>>", f"=ROUNDUP(ROUND({DB['hs_factor']}*B34,6),0)", "pu", "0", None),
    (36, "High-set equivalent, 33 kV primary", "=B35*B21", "A", "#,##0", None),
    (37, "Internal fault at 33 kV terminals", f"={FL['hv_pu']}", "pu", "0.0", '=IF(B35<B37,"PASS","FAIL")'),
    (38, "2nd harmonic restraint (inrush)", 15, "%", "0", None),
    (39, "5th harmonic restraint (over-excitation)", 20, "%", "0", None),
]
for rr, lab, f, u, fmt, chk in dr:
    put(ws, f"A{rr}", lab, wrap=True)
    put(ws, f"B{rr}", f, kind="input" if isinstance(f, int) else None, fmt=fmt)
    put(ws, f"C{rr}", u)
    if chk:
        put(ws, f"D{rr}", chk, align="center")
    else:
        put(ws, f"D{rr}", "", border=True)
put(ws, "D38", "Typical numerical relay default, adjust on commissioning", wrap=True)
put(ws, "D39", "Typical numerical relay default", wrap=True)
put(ws, "D35", "Above through-fault with margin, below internal fault level", wrap=True)
put(ws, "D23", "Relay applies vector-group compensation (Dyn11) and CT-ratio matching in software", wrap=True)
checks(ws, "D27:D27"); checks(ws, "D33:D33"); checks(ws, "D37:D37")

# --- D. REF
put(ws, "A42", "D. Restricted earth fault (64R), high impedance", border=False, bold=True)
hdr(ws, 43, ["Parameter", "Value", "Unit", "Check / note"], height=22)
rf = [
    (44, "CT-4R phase CT primary", f"={CT['CT4R']}", "A", "0", None),
    (45, "CT-7 neutral CT primary", f"={CT['CT7']}", "A", "0", '=IF(B44=B45,"PASS","FAIL")'),
    (46, "External fault current (11 kV three-phase)", f"={FL['Isc11']}", "A", "#,##0", None),
    (47, "Secondary external fault current", "=B46/B44*CT_Sizing!$H$17", "A", "0.00", None),
    (48, "Rct", f"={DB['Rct']}", "ohm", "0.00", None),
    (49, "Stability voltage Vs = I_ext x (Rct + lead loop)", f"=B47*(B48+{DB['R_lead']})", "V", "0.0", None),
    (50, "Relay current setting Is", f"={DB['ref_is']}", "A", "0.00", None),
    (51, "Stabilising resistor Rs = Vs / Is", "=B49/B50", "ohm", "0", None),
    (52, "Nominal dissipation at setting (Vs x Is)", "=B49*B50", "W", "0.0", None),
    (53, "CT Vk required (2 x Vs)", "=2*B49", "V", "0.0", None),
    (54, "Primary operating current Ip = ratio x (Is + 4 x Im)", f"=B44*(B50+4*{DB['ref_im']})", "A", "0.0", None),
    (55, "Coverage of NER current", f"=B54/{DB['ner_i']}*100", "%", "0.0", f'=IF(B55<={DB["ref_cov"]},"PASS","FAIL")'),
]
for rr, lab, f, u, fmt, chk in rf:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", f, fmt=fmt); put(ws, f"C{rr}", u)
    put(ws, f"D{rr}", chk if chk else "", align="center" if chk else None)
put(ws, "D45", '=IF(B44=B45,"PASS","FAIL")', align="center")
put(ws, "D49", "Stabilises for external fault with one CT fully saturated", wrap=True)
put(ws, "D51", "Check whether a non-linear resistor (metrosil) is needed for internal fault voltage", wrap=True)
checks(ws, "D45:D45"); checks(ws, "D55:D55")

# --- E. LV
put(ws, "A58", "E. LV protection: ACB (LSIG) and outgoing MCCB", border=False, bold=True)
hdr(ws, 59, ["Parameter", "Value", "Unit", "Check / note"], height=22)
lv = [
    (60, "Station Tx LV full-load current", f"={FL['I_FLstrLV']}", "A", "0.0", None),
    (61, "ACB frame In", f"={DB['acb_in']}", "A", "0", None),
    (62, "Long-time setting Ir / In", f"=CEILING(ROUND(B60/B61,6),0.05)", "", "0.00", None),
    (63, "Long-time pickup Ir", "=B62*B61", "A", "0", '=IF(B63>=B60,"PASS","FAIL")'),
    (64, "Long-time delay tr (at 6 x Ir)", f"={DB['tr']}", "s", "0", None),
    (65, "Short-time pickup Isd", f"={DB['isd_mult']}*B63", "A", "0", None),
    (66, "Short-time delay tsd", f"={DB['tsd']}", "s", "0.00", None),
    (67, "Instantaneous Ii", "OFF", "", None, None),
    (68, "Ground-fault pickup Ig", f"={DB['ig_ratio']}*B61", "A", "0", None),
    (69, "Ground-fault delay tg", f"={DB['tsd']}", "s", "0.00", None),
    (70, "415 V three-phase fault level", f"={FL['IscLVkA']}", "kA", "0.00", '=IF(B65<=0.8*B70*1000,"PASS","FAIL")'),
    (71, "Minimum ACB / MCCB breaking capacity", f"={FL['IcuLV']}", "kA", "0.0", None),
    (72, "Largest outgoing MCCB In", f"={DB['mccb_in']}", "A", "0", None),
    (73, "MCCB instantaneous Im", f"={DB['mccb_im']}*B72", "A", "0", None),
    (74, "Time discrimination: tsd minus MCCB clearing time", f"=B66-{DB['mccb_t']}", "s", "0.000", '=IF(B74>=0.1,"PASS","FAIL")'),
]
for rr, lab, f, u, fmt, chk in lv:
    put(ws, f"A{rr}", lab, wrap=True); put(ws, f"B{rr}", f, fmt=fmt, align="right" if f == "OFF" else None); put(ws, f"C{rr}", u)
    put(ws, f"D{rr}", chk if chk else "", align="center" if chk else None)
put(ws, "D67", "Disabled to keep time selectivity with downstream MCCBs", wrap=True)
put(ws, "D70", '=IF(B65<=0.8*B70*1000,"PASS","FAIL")', align="center")
put(ws, "D71", "Selected from the standard LV breaker list", wrap=True)
put(ws, "D65", "Must be below minimum fault level at the end of the busbar (check on site data)", wrap=True)
checks(ws, "D63:D63"); checks(ws, "D70:D70"); checks(ws, "D74:D74")
widths(ws, [48, 20, 12, 14, 11, 12, 12, 11, 13, 9, 13, 13, 11, 10, 11, 13, 11, 12, 50, 14])
ws.freeze_panes = "C4"

RS = {
    "R-F": 6, "R-S": 7, "R-I": 8, "R-H": 9, "R-EF-F": 14, "R-EF-I": 15, "R-EF-N": 16, "R-EF-H": 17,
}

# =====================================================================
# COORDINATION
# =====================================================================
ws = S["Coordination"]
title(ws, "Time Grading and Selectivity Check",
      "Required margin between each relay and the next upstream device is taken from Design_Basis. 'No operation' means the relay stays below pickup, so selectivity is assured.")
colsC = ["Relay", "Location", "Fault current seen (A)", "Pickup (A)", "PSM", "Operating time (s)", "Required minimum (s)", "Margin achieved (s)", "Check"]


def scen(row, text):
    put(ws, f"A{row}", text, border=False, bold=True)
    hdr(ws, row + 1, colsC, height=30)


scen(4, "Scenario A: three-phase fault at 11 kV feeder terminals")
A = [
    (6, "R-F", "11 kV feeder 51", f"={FL['Isc11']}", "=Relay_Settings!H6", "=Relay_Settings!O6"),
    (7, "R-S", "11 kV station Tx feeder 51", f"={FL['Isc11']}", "=Relay_Settings!H7", f"=Relay_Settings!N7*{k}/(E7^{al}-1)"),
    (8, "R-I", "11 kV incomer 51", f"={FL['Isc11']}", "=Relay_Settings!H8", "=Relay_Settings!O8"),
    (9, "R-H", "33 kV incomer 51", f"={FL['I11at33']}", "=Relay_Settings!H9", "=Relay_Settings!O9"),
]
for rr, rid, loc, i, p, t in A:
    put(ws, f"A{rr}", rid, bold=True); put(ws, f"B{rr}", loc); put(ws, f"C{rr}", i, fmt="#,##0.0"); put(ws, f"D{rr}", p, fmt="0.0")
    put(ws, f"E{rr}", f"=C{rr}/D{rr}", fmt="0.00"); put(ws, f"F{rr}", t, fmt="0.000")
for rr in (6, 7):
    for c in "GHI":
        put(ws, f"{c}{rr}", "n/a", align="center")
put(ws, "G8", f"=MAX(F6,F7)+{mg}", fmt="0.000"); put(ws, "H8", "=F8-MAX(F6,F7)", fmt="0.000"); put(ws, "I8", f'=IF(H8>={mg}-0.000001,"PASS","FAIL")', align="center")
put(ws, "G9", f"=F8+{mg}", fmt="0.000"); put(ws, "H9", "=F9-F8", fmt="0.000"); put(ws, "I9", f'=IF(H9>={mg}-0.000001,"PASS","FAIL")', align="center")

scen(11, "Scenario B: three-phase fault on the 415 V bus")
put(ws, "A13", "ACB", bold=True); put(ws, "B13", "LV incomer ACB (tsd)"); put(ws, "C13", f"={FL['IscLV']}", fmt="#,##0"); put(ws, "D13", "=Relay_Settings!B65", fmt="0")
put(ws, "E13", "=C13/D13", fmt="0.00"); put(ws, "F13", "=Relay_Settings!B66", fmt="0.000")
for c in "GHI":
    put(ws, f"{c}13", "n/a", align="center")
put(ws, "A14", "R-S", bold=True); put(ws, "B14", "11 kV station Tx feeder 51"); put(ws, "C14", f"={FL['ILVat11']}", fmt="#,##0.0"); put(ws, "D14", "=Relay_Settings!H7", fmt="0.0")
put(ws, "E14", "=C14/D14", fmt="0.00"); put(ws, "F14", "=Relay_Settings!O7", fmt="0.000")
put(ws, "G14", f"=F13+{mg}", fmt="0.000"); put(ws, "H14", "=F14-F13", fmt="0.000"); put(ws, "I14", f'=IF(H14>={mg}-0.000001,"PASS","FAIL")', align="center")
put(ws, "A15", "R-I", bold=True); put(ws, "B15", "11 kV incomer 51"); put(ws, "C15", f"={FL['ILVat11']}", fmt="#,##0.0"); put(ws, "D15", "=Relay_Settings!H8", fmt="0.0")
put(ws, "E15", "=C15/D15", fmt="0.00"); put(ws, "F15", '=IF(E15<1,"No operation","Operates")')
for c in "GH":
    put(ws, f"{c}15", "n/a", align="center")
put(ws, "I15", '=IF(E15<1,"PASS","FAIL")', align="center")
put(ws, "A16", "R-H", bold=True); put(ws, "B16", "33 kV incomer 51"); put(ws, "C16", f"={FL['ILVat11']}*{DB['V_mv']}/{DB['V_hv']}", fmt="#,##0.0"); put(ws, "D16", "=Relay_Settings!H9", fmt="0.0")
put(ws, "E16", "=C16/D16", fmt="0.00"); put(ws, "F16", '=IF(E16<1,"No operation","Operates")')
for c in "GH":
    put(ws, f"{c}16", "n/a", align="center")
put(ws, "I16", '=IF(E16<1,"PASS","FAIL")', align="center")

scen(18, "Scenario C: 11 kV earth fault (NER-limited)")
EFS = [
    (20, "R-EF-F", "11 kV feeder 51N", 14, None),
    (21, "R-EF-I", "11 kV incomer 51N", 15, 20),
    (22, "R-EF-N", "NER 51G", 16, 21),
]
for rr, rid, loc, rsr, prev in EFS:
    put(ws, f"A{rr}", rid, bold=True); put(ws, f"B{rr}", loc); put(ws, f"C{rr}", f"={DB['ner_i']}", fmt="#,##0")
    put(ws, f"D{rr}", f"=Relay_Settings!H{rsr}", fmt="0.0"); put(ws, f"E{rr}", f"=C{rr}/D{rr}", fmt="0.00")
    put(ws, f"F{rr}", f"=Relay_Settings!O{rsr}", fmt="0.000")
    if prev is None:
        for c in "GHI":
            put(ws, f"{c}{rr}", "n/a", align="center")
    else:
        put(ws, f"G{rr}", f"=F{prev}+{mg}", fmt="0.000"); put(ws, f"H{rr}", f"=F{rr}-F{prev}", fmt="0.000")
        put(ws, f"I{rr}", f'=IF(H{rr}>={mg}-0.000001,"PASS","FAIL")', align="center")
put(ws, "A24", "Overall clearing", border=False, bold=True)
put(ws, "A25", "Worst-case backup clearing time for an 11 kV bus fault (33 kV incomer 51)"); put(ws, "F25", "=F9", fmt="0.000"); put(ws, "G25", "s")
put(ws, "A26", "Worst-case backup clearing time for an 11 kV earth fault (NER 51G)"); put(ws, "F26", "=F22", fmt="0.000"); put(ws, "G26", "s")
checks(ws, "I8:I9"); checks(ws, "I14:I16"); checks(ws, "I21:I22")
widths(ws, [12, 30, 16, 12, 9, 16, 16, 16, 10])

# =====================================================================
# METERING SCHEDULE
# =====================================================================
ws = S["Metering_Schedule"]
title(ws, "Metering Schedule",
      "CT and PT data are linked from CT_Sizing and PT_Selection so the schedule always matches the calculations. Meter class and wiring to be confirmed against the utility's metering code.")
hdr(ws, 4, ["Tag", "Location", "Purpose", "Meter class", "CT tag", "CT ratio", "CT class", "CT rated burden (VA)", "CT loading (%)",
            "PT tag", "PT ratio", "PT class", "Wiring", "Measured quantities", "CT check"])
meters = [
    (5, "M-1", "33 kV incomer", "Revenue main meter", "0.2S", "MCT-1", 23, "0.2S", "PT-1 W1", 5, "0.2", "3-phase 4-wire", "kWh, kVAh, kVArh (import/export), kW, kVA, PF, V, I, demand"),
    (6, "M-1C", "33 kV incomer", "Revenue check meter", "0.2S", "MCT-1", 23, "0.2S", "PT-1 W1", 5, "0.2", "3-phase 4-wire", "Same as main meter"),
    (7, "M-2", "11 kV incomer", "Incomer energy / check", "0.5S", "MCT-2", 24, "0.5S", "PT-2 W1", 7, "0.5", "3-phase 4-wire", "kWh, kVAh, kVArh, kW, kVA, PF, V, I"),
    (8, "M-3", "11 kV feeder 1", "Feeder energy accounting", "0.5S", "MCT-3", 25, "0.5S", "PT-2 W1", 7, "0.5", "3-phase 4-wire", "kWh, kVArh, kW, PF, I"),
    (9, "M-4", "11 kV feeder 2", "Feeder energy accounting", "0.5S", "MCT-3", 25, "0.5S", "PT-2 W1", 7, "0.5", "3-phase 4-wire", "kWh, kVArh, kW, PF, I"),
    (10, "M-5", "11 kV feeder 3", "Feeder energy accounting", "0.5S", "MCT-3", 25, "0.5S", "PT-2 W1", 7, "0.5", "3-phase 4-wire", "kWh, kVArh, kW, PF, I"),
    (11, "M-6", "11 kV feeder 4", "Feeder energy accounting", "0.5S", "MCT-3", 25, "0.5S", "PT-2 W1", 7, "0.5", "3-phase 4-wire", "kWh, kVArh, kW, PF, I"),
    (12, "M-7", "11 kV station Tx feeder", "Station auxiliary supply", "0.5S", "MCT-4", 26, "0.5S", "PT-2 W1", 7, "0.5", "3-phase 4-wire", "kWh, kVAh, kW, PF, I"),
    (13, "M-8", "415 V LV incomer", "Station auxiliary consumption", "0.5S", "MCT-5", 27, "0.5S", "Direct 415 V", None, "n/a", "3-phase 4-wire, CT-operated", "kWh, kVAh, kW, kVA, PF, V, I, THD"),
]
for rr, tag, loc, purp, mcls, ctt, ctrow, ctcls, ptt, ptrow, ptcls, wiring, qty in meters:
    put(ws, f"A{rr}", tag, bold=True); put(ws, f"B{rr}", loc, wrap=True); put(ws, f"C{rr}", purp, wrap=True); put(ws, f"D{rr}", mcls, align="center")
    put(ws, f"E{rr}", ctt, align="center")
    put(ws, f"F{rr}", f"=CT_Sizing!J{ctrow}", align="center")
    put(ws, f"G{rr}", ctcls, align="center")
    put(ws, f"H{rr}", f"=CT_Sizing!O{ctrow}", fmt="0.0")
    put(ws, f"I{rr}", f"=CT_Sizing!P{ctrow}", fmt="0")
    put(ws, f"J{rr}", ptt, align="center")
    if ptrow:
        put(ws, f"K{rr}", f"=PT_Selection!F{ptrow}", wrap=True)
    else:
        put(ws, f"K{rr}", "n/a", align="center")
    put(ws, f"L{rr}", ptcls, align="center"); put(ws, f"M{rr}", wiring, wrap=True); put(ws, f"N{rr}", qty, wrap=True)
    put(ws, f"O{rr}", f"=CT_Sizing!Q{ctrow}", align="center")
checks(ws, "O5:O13")
put(ws, "A16", "Notes", border=False, bold=True)
for i, t in enumerate([
    "1. Main and check meters at the revenue point follow the common practice of two independent meters; confirm the exact requirement with the distribution utility / CEA metering regulations.",
    "2. Energy meters to IS 14697 / IEC 62053-22 (class 0.2S, 0.5S); CT cores to IS 2705 / IEC 61869-2. Verify the clauses before quoting them formally.",
    "3. Metering cores are separate from protection cores. Metering CT secondaries are shorted at the test terminal block, never opened.",
]):
    ws.cell(row=17 + i, column=1, value=t).font = Font(name=FN, size=9, color="404040")
widths(ws, [8, 22, 24, 10, 9, 11, 9, 12, 11, 13, 26, 9, 18, 40, 10])
ws.freeze_panes = "C5"

# =====================================================================
# PROTECTION SCHEDULE
# =====================================================================
ws = S["Protection_Schedule"]
title(ws, "Protection Schedule and Device List",
      "Device numbers per IEEE C37.2. Key settings are linked from Relay_Settings, so any change to the design basis updates this schedule.")
hdr(ws, 4, ["Sl", "Device", "Function", "Location", "Input", "Key settings", "Action"])


def idmt_text(rr, extra=""):
    return (f'="Pickup "&TEXT(Relay_Settings!H{rr},"0")&" A (PS "&TEXT(Relay_Settings!G{rr},"0.00")&"), SI curve, TMS "'
            f'&TEXT(Relay_Settings!N{rr},"0.000")&" (t = "&TEXT(Relay_Settings!O{rr},"0.00")&" s at "&TEXT(Relay_Settings!I{rr},"#,##0")&" A)"{extra}')


ps_rows = [
    ("50/51", "Phase overcurrent", "33 kV incomer", "CT-1", idmt_text(9, '&"; I>> "&TEXT(Relay_Settings!P9,"#,##0")&" A"'), "Trip CB-1"),
    ("50N/51N", "Earth fault", "33 kV incomer", "CT-1 residual", idmt_text(17), "Trip CB-1"),
    ("87T", "Transformer differential", "T1 (both sides)", "CT-2, CT-4",
     '="Is1 "&TEXT(Relay_Settings!B28,"0.00")&" pu, slope "&TEXT(Relay_Settings!B30,"0")&"/"&TEXT(Relay_Settings!B31,"0")&" %, breakpoint "&TEXT(Relay_Settings!B32,"0.0")&" pu, I>> "&TEXT(Relay_Settings!B35,"0")&" pu; 2nd harm. "&TEXT(Relay_Settings!B38,"0")&" %"',
     "Trip CB-1 and CB-2 via 86"),
    ("64R", "Restricted earth fault (high impedance)", "T1 11 kV winding", "CT-4R, CT-7",
     '="Is "&TEXT(Relay_Settings!B50,"0.00")&" A, Rs "&TEXT(Relay_Settings!B51,"0")&" ohm, Vs "&TEXT(Relay_Settings!B49,"0.0")&" V, covers "&TEXT(Relay_Settings!B55,"0")&" % of NER current"',
     "Trip CB-1 and CB-2 via 86"),
    ("63", "Buchholz relay", "T1 main tank", "Mechanical", "Alarm on gas, trip on oil surge", "Alarm / trip via 86"),
    ("63P", "Pressure relief device", "T1 main tank", "Mechanical", "Trip on pressure rise", "Trip via 86"),
    ("49", "Winding / oil temperature", "T1", "WTI / OTI contacts", "Alarm and trip stages set from manufacturer's thermal limits", "Alarm, then trip via 86"),
    ("71", "Oil level", "T1 conservator", "Mechanical", "Low oil level alarm", "Alarm"),
    ("86", "Lockout relay (hand reset)", "T1 protection panel", "From 87T, 64R, 63, 63P, 49", "Hand-reset, blocks closing until investigated", "Trips CB-1 and CB-2"),
    ("50/51", "Phase overcurrent", "11 kV incomer", "CT-3", idmt_text(8) + "&\"; instantaneous disabled\"", "Trip CB-2"),
    ("50N/51N", "Earth fault", "11 kV incomer", "CT-3 residual", idmt_text(15), "Trip CB-2"),
    ("51G", "NER earth fault backup", "T1 neutral", "CT-7", idmt_text(16), "Trip CB-1 and CB-2"),
    ("59N", "Neutral voltage displacement", "11 kV bus", "PT-2 W3 (open delta)", "Time delay above the 51N chain; pickup to be set from site earthing data", "Alarm / trip CB-2"),
    ("50/51", "Phase overcurrent (4 feeders)", "11 kV outgoing feeders", "CT-5", idmt_text(6, '&"; I>> "&TEXT(Relay_Settings!P6,"#,##0")&" A"'), "Trip feeder CB"),
    ("50N/51N", "Earth fault (5 feeders)", "11 kV feeders and station Tx feeder", "CT-9 (CBCT)", idmt_text(14), "Trip feeder CB"),
    ("50/51", "Phase overcurrent", "11 kV station Tx feeder", "CT-6", idmt_text(7, '&"; I>> "&TEXT(Relay_Settings!P7,"#,##0")&" A"'), "Trip feeder CB"),
    ("49", "Winding temperature", "Station Tx", "WTI contacts", "Alarm and trip from manufacturer's limits", "Alarm / trip feeder CB"),
    ("LSIG", "ACB long, short, ground-fault trip unit", "LV incomer ACB", "Built-in sensors",
     '="Ir "&TEXT(Relay_Settings!B63,"0")&" A, tr "&TEXT(Relay_Settings!B64,"0")&" s; Isd "&TEXT(Relay_Settings!B65,"0")&" A, tsd "&TEXT(Relay_Settings!B66,"0.00")&" s; Ii OFF; Ig "&TEXT(Relay_Settings!B68,"0")&" A, tg "&TEXT(Relay_Settings!B69,"0.00")&" s"',
     "Trip ACB"),
    ("MCCB", "Thermal-magnetic / electronic", "LV outgoing feeders", "Built-in",
     '="Largest MCCB "&TEXT(Relay_Settings!B72,"0")&" A, Im "&TEXT(Relay_Settings!B73,"0")&" A; breaking capacity at least "&TEXT(Relay_Settings!B71,"0")&" kA"', "Trip MCCB"),
]
for i, (dev, fn_, loc, inp, setting, action) in enumerate(ps_rows):
    rr = 5 + i
    put(ws, f"A{rr}", i + 1, align="center"); put(ws, f"B{rr}", dev, bold=True, align="center"); put(ws, f"C{rr}", fn_, wrap=True)
    put(ws, f"D{rr}", loc, wrap=True); put(ws, f"E{rr}", inp, wrap=True)
    put(ws, f"F{rr}", setting, wrap=True); put(ws, f"G{rr}", action, wrap=True)
    ws.row_dimensions[rr].height = 40
widths(ws, [5, 10, 32, 28, 22, 80, 26])
ws.freeze_panes = "C5"

# =====================================================================
# READ ME
# =====================================================================
ws = S["Read_Me"]
title(ws, "Protection and Metering Design: HV / MV / LV Chain (33 kV, 11 kV, 415 V)")
lines = [
    ("Purpose", "Calculation workbook behind the protection and metering single line diagrams (SLD_01 to SLD_04). Every CT ratio, PT ratio, burden and relay setting on the drawings comes from this file."),
    ("Status", "Educational / portfolio design based on stated assumptions. Not approved for construction or utility submission."),
    ("How to use", "Change blue cells on Design_Basis (grid fault level, transformer size, loads, CT data). All other sheets recalculate."),
    ("Colour code", "Blue text on yellow = input or assumption.  Black = formula.  Green = link from another sheet.  Green / red cells = PASS / FAIL checks."),
    ("Method", "Per-unit fault levels, preferred-ratio CT selection, 5P20 ALF check, PS-class knee-point and high-impedance REF, IEC Standard Inverse grading with 0.3 s margin."),
    ("Limits", "No cable impedance, motor contribution or DC offset. Feeder instantaneous settings need remote-end fault levels. Settings are design values, not site commissioning values."),
]
for i, (a, b) in enumerate(lines):
    put(ws, f"A{3 + i}", a, bold=True, border=False)
    put(ws, f"B{3 + i}", b, wrap=True, border=False)
    ws.row_dimensions[3 + i].height = 32
put(ws, "A10", "Sheet index", bold=True, border=False)
idx = [("Design_Basis", "All inputs, assumptions and standard value lists"),
       ("Fault_Level", "Three-phase fault levels, full-load and reflected currents, minimum breaker ratings"),
       ("CT_Sizing", "Protection (5P20), differential / REF (PS) and metering CT selection with checks"),
       ("PT_Selection", "Voltage transformer ratios, classes and burden check"),
       ("Relay_Settings", "IDMT settings, 87T, 64R and LV trip unit settings"),
       ("Coordination", "Time grading scenarios for phase, LV and earth faults"),
       ("Metering_Schedule", "Meter list with linked CT / PT data"),
       ("Protection_Schedule", "Device list with linked settings and trip actions")]
for i, (a, b) in enumerate(idx):
    put(ws, f"A{11 + i}", a, border=False); put(ws, f"B{11 + i}", b, border=False)
put(ws, "A20", "Check summary", bold=True, border=False)
pass_terms = []
fail_terms = []
for sh, rngs in CHECK_RANGES.items():
    for rg in rngs:
        pass_terms.append(f'COUNTIF({sh}!{rg},"PASS")')
        fail_terms.append(f'COUNTIF({sh}!{rg},"FAIL")')
put(ws, "A21", "Checks passed", border=False); put(ws, "B21", "=" + "+".join(pass_terms), border=False, align="left")
put(ws, "A22", "Checks failed", border=False); put(ws, "B22", "=" + "+".join(fail_terms), border=False, align="left")
put(ws, "A23", "Overall", border=False, bold=True); put(ws, "B23", '=IF(B22=0,"ALL CHECKS PASS","REVIEW FAILED CHECKS")', border=False, bold=True, align="left")
widths(ws, [22, 120])

wb.save(OUT)
print("saved", OUT)
print({k: v for k, v in DBR.items() if k in ('R_lead', 'S_src', 'ref_cov')})
