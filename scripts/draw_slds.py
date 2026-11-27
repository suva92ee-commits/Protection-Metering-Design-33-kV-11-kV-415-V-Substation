"""Draw the four SLD sheets to PDF, PNG and DXF from one set of primitives.
All numbers on the drawings are read from the recalculated workbook."""
import math
import openpyxl
import ezdxf
from ezdxf.enums import TextEntityAlignment
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Circle, Rectangle, Polygon

XL = "/home/claude/protection-metering-slds/calculations/Protection_Metering_Calcs.xlsx"
OUTD = "/home/claude/protection-metering-slds/drawings"
IMGD = "/home/claude/protection-metering-slds/images"
wbv = openpyxl.load_workbook(XL, data_only=True)


def V(sh, a):
    return wbv[sh][a].value


def n(x, d=0):
    return f"{x:,.{d}f}" if d else f"{x:,.0f}"


COL = {"k": "#000000", "r": "#c00000", "b": "#0044aa", "g": "#7f7f7f"}
DXFC = {"k": 7, "r": 1, "b": 5, "g": 8}
LAYER = {"k": "POWER", "r": "PROTECTION", "b": "METERING", "g": "TEXT"}
VALID_LW = [0, 5, 9, 13, 15, 18, 20, 25, 30, 35, 40, 50, 53, 60, 70, 80, 90, 100, 106, 120, 140, 158, 200, 211]


class Canvas:
    def __init__(self):
        self.ops = []

    def line(self, x1, y1, x2, y2, lw=0.35, col="k", dash=False):
        self.ops.append(("line", x1, y1, x2, y2, lw, col, dash))

    def poly(self, pts, lw=0.35, col="k", closed=False, fill=False):
        self.ops.append(("poly", pts, lw, col, closed, fill))

    def rect(self, x, y, w, h, lw=0.35, col="k", fill=None, dash=False):
        self.ops.append(("rect", x, y, w, h, lw, col, fill, dash))

    def circle(self, x, y, r, lw=0.35, col="k", fill=False):
        self.ops.append(("circle", x, y, r, lw, col, fill))

    def text(self, x, y, s, h=2.4, anchor="left", rot=0, bold=False, col="k"):
        self.ops.append(("text", x, y, s, h, anchor, rot, bold, col))

    def dot(self, x, y, r=0.9, col="k"):
        self.ops.append(("circle", x, y, r, 0.2, col, True))

    # ---- renderers
    def to_mpl(self, path_pdf, path_png):
        fig = plt.figure(figsize=(420 / 25.4, 297 / 25.4))
        ax = fig.add_axes([0, 0, 1, 1])
        ax.set_xlim(0, 420); ax.set_ylim(0, 297); ax.set_aspect("equal"); ax.axis("off")
        mm = 72 / 25.4
        for op in self.ops:
            t = op[0]
            if t == "line":
                _, x1, y1, x2, y2, lw, col, dash = op
                ax.plot([x1, x2], [y1, y2], color=COL[col], lw=lw * mm, solid_capstyle="butt",
                        linestyle=(0, (4, 2.5)) if dash else "-")
            elif t == "poly":
                _, pts, lw, col, closed, fill = op
                if fill:
                    ax.add_patch(Polygon(pts, closed=True, facecolor=COL[col], edgecolor=COL[col], lw=0.2))
                else:
                    xs = [p[0] for p in pts] + ([pts[0][0]] if closed else [])
                    ys = [p[1] for p in pts] + ([pts[0][1]] if closed else [])
                    ax.plot(xs, ys, color=COL[col], lw=lw * mm, solid_joinstyle="miter")
            elif t == "rect":
                _, x, y, w, h, lw, col, fill, dash = op
                ax.add_patch(Rectangle((x, y), w, h, fill=fill is not None, facecolor=fill or "none", edgecolor=COL[col],
                                       lw=lw * mm, linestyle=(0, (4, 2.5)) if dash else "-"))
            elif t == "circle":
                _, x, y, r, lw, col, fill = op
                ax.add_patch(Circle((x, y), r, fill=fill, facecolor=COL[col] if fill else "none", edgecolor=COL[col], lw=lw * mm))
            elif t == "text":
                _, x, y, s, h, anchor, rot, bold, col = op
                ax.text(x, y, s, fontsize=h * 3.94, ha=anchor, va="baseline", rotation=rot, color=COL[col],
                        fontweight="bold" if bold else "normal", family=["Liberation Sans", "DejaVu Sans"])
        fig.savefig(path_pdf)
        fig.savefig(path_png, dpi=130)
        plt.close(fig)

    def to_dxf(self, path):
        doc = ezdxf.new("R2010", setup=True)
        doc.units = 4
        doc.styles.add("ARIAL", font="arial.ttf")
        for ln, ci in (("POWER", 7), ("PROTECTION", 1), ("METERING", 5), ("TEXT", 8), ("FRAME", 7)):
            if ln not in doc.layers:
                doc.layers.add(ln, color=ci)
        msp = doc.modelspace()

        def lw_of(lw):
            v = lw * 100
            return min(VALID_LW, key=lambda a: abs(a - v))

        for op in self.ops:
            t = op[0]
            if t == "line":
                _, x1, y1, x2, y2, lw, col, dash = op
                msp.add_line((x1, y1), (x2, y2), dxfattribs={"layer": LAYER[col], "lineweight": lw_of(lw),
                                                           "linetype": "DASHED" if dash else "Continuous", "ltscale": 0.6})
            elif t == "poly":
                _, pts, lw, col, closed, fill = op
                if fill:
                    h = msp.add_hatch(color=DXFC[col], dxfattribs={"layer": LAYER[col]})
                    h.paths.add_polyline_path(pts, is_closed=True)
                else:
                    msp.add_lwpolyline(pts, close=closed, dxfattribs={"layer": LAYER[col], "lineweight": lw_of(lw)})
            elif t == "rect":
                _, x, y, w, h, lw, col, fill, dash = op
                msp.add_lwpolyline([(x, y), (x + w, y), (x + w, y + h), (x, y + h)], close=True,
                                   dxfattribs={"layer": LAYER[col], "lineweight": lw_of(lw),
                                               "linetype": "DASHED" if dash else "Continuous", "ltscale": 0.6})
            elif t == "circle":
                _, x, y, r, lw, col, fill = op
                if fill:
                    pts = [(x + r * math.cos(a * math.pi / 8), y + r * math.sin(a * math.pi / 8)) for a in range(16)]
                    h = msp.add_hatch(color=DXFC[col], dxfattribs={"layer": LAYER[col]})
                    h.paths.add_polyline_path(pts, is_closed=True)
                else:
                    msp.add_circle((x, y), r, dxfattribs={"layer": LAYER[col], "lineweight": lw_of(lw)})
            elif t == "text":
                _, x, y, s, h, anchor, rot, bold, col = op
                e = msp.add_text(s, dxfattribs={"height": h, "style": "ARIAL", "layer": LAYER[col] if col != "k" else "TEXT",
                                                "rotation": rot, "color": DXFC[col]})
                al = {"left": TextEntityAlignment.LEFT, "center": TextEntityAlignment.CENTER, "right": TextEntityAlignment.RIGHT}[anchor]
                e.set_placement((x, y), align=al)
        doc.saveas(path)


# ---------------------------------------------------------------- symbols
def breaker(c, x, y, s=5.0, col="k", lw=0.45):
    c.rect(x - s / 2, y - s / 2, s, s, lw=lw, col=col, fill="#ffffff")
    c.line(x - s / 2, y - s / 2, x + s / 2, y + s / 2, lw=0.3, col=col)
    c.line(x - s / 2, y + s / 2, x + s / 2, y - s / 2, lw=0.3, col=col)


def isolator(c, x, y, col="k"):
    c.line(x, y + 3, x, y + 1.5)
    c.line(x - 1.4, y + 1.5, x + 1.4, y + 1.5)
    c.line(x, y - 3, x, y - 1.5)
    c.line(x, y - 1.5, x + 2.4, y + 1.7, lw=0.45)


def ct(c, x, y, r=2.1, col="k"):
    c.circle(x, y, r, lw=0.4, col=col)


def pt(c, x, y, r=3.2, col="k"):
    c.circle(x, y + r * 0.55, r, lw=0.4, col=col)
    c.circle(x, y - r * 0.55, r, lw=0.4, col=col)


def ground(c, x, y, col="k"):
    c.line(x, y, x, y - 3)
    c.line(x - 4, y - 3, x + 4, y - 3, lw=0.5)
    c.line(x - 2.6, y - 4.6, x + 2.6, y - 4.6, lw=0.5)
    c.line(x - 1.2, y - 6.2, x + 1.2, y - 6.2, lw=0.5)


def transformer(c, x, y, r=9.0, gap=12.0, delta_top=True, star_bot=True):
    yu, yl = y + gap / 2, y - gap / 2
    c.circle(x, yu, r, lw=0.5); c.circle(x, yl, r, lw=0.5)
    if delta_top:
        s = 3.2
        c.poly([(x, yu + s), (x - s * 1.05, yu - s * 0.7), (x + s * 1.05, yu - s * 0.7)], lw=0.35, closed=True)
    if star_bot:
        s = 3.0
        c.line(x, yl, x, yl + s, lw=0.35)
        c.line(x, yl, x - s * 0.87, yl - s * 0.5, lw=0.35)
        c.line(x, yl, x + s * 0.87, yl - s * 0.5, lw=0.35)
    return yu + r, yl - r  # top, bottom terminals


def arrow_dn(c, x, y, col="k"):
    c.poly([(x, y), (x - 1.8, y + 4), (x + 1.8, y + 4)], closed=True, fill=True, col=col)


def arrow_rt(c, x, y, col="r"):
    c.poly([(x, y), (x - 4, y + 1.6), (x - 4, y - 1.6)], closed=True, fill=True, col=col)


def relay(c, x, y, w, lines, col="r", h=2.1, pad=1.6, lead=3.3, title_bold=True):
    ht = pad * 2 + lead * len(lines) - (lead - h)
    c.rect(x, y, w, ht, lw=0.4, col=col, fill="#ffffff")
    ty = y + ht - pad - h
    for i, s in enumerate(lines):
        c.text(x + 1.5, ty - i * lead, s, h=h, bold=(i == 0 and title_bold), col="k")
    return ht


def frame(c, sheet_no, title_txt, sub_txt):
    c.rect(10, 10, 400, 277, lw=0.7)
    # title block
    x0, y0, w, h = 205, 10, 205, 44
    c.rect(x0, y0, w, h, lw=0.6)
    c.line(x0, y0 + 30, x0 + w, y0 + 30, lw=0.4)
    c.line(x0, y0 + 16, x0 + w, y0 + 16, lw=0.4)
    c.line(x0 + 120, y0, x0 + 120, y0 + 16, lw=0.4)
    c.line(x0 + 160, y0, x0 + 160, y0 + 16, lw=0.4)
    c.text(x0 + 3, y0 + 36, "PROTECTION AND METERING SLDs: 33 kV / 11 kV / 415 V SYSTEM", h=3.4, bold=True)
    c.text(x0 + 3, y0 + 31.6, "Portfolio design project. Educational design on stated assumptions, not for construction.", h=2.0, col="g")
    c.text(x0 + 3, y0 + 23.5, title_txt, h=3.6, bold=True)
    c.text(x0 + 3, y0 + 18.2, sub_txt, h=2.2)
    c.text(x0 + 3, y0 + 11.5, "PROJECT BY", h=1.7, col="g"); c.text(x0 + 3, y0 + 6, "Suvadeep Mallik", h=2.6)
    c.text(x0 + 3, y0 + 2.3, "B.Tech Electrical Engineering", h=1.8, col="g")
    c.text(x0 + 123, y0 + 11.5, "SHEET", h=1.7, col="g"); c.text(x0 + 123, y0 + 6, f"{sheet_no} of 4", h=2.8, bold=True)
    c.text(x0 + 123, y0 + 2.3, "SCALE: NTS", h=1.8, col="g")
    c.text(x0 + 163, y0 + 11.5, "REV / DATE", h=1.7, col="g"); c.text(x0 + 163, y0 + 6, "A / 27-11-2026", h=2.4)
    c.text(x0 + 163, y0 + 2.3, f"SLD_0{sheet_no}", h=1.8, col="g")


def legend(c, x, y):
    c.text(x, y, "LEGEND", h=2.8, bold=True)
    yy = y - 9
    breaker(c, x + 4, yy, s=4.2); c.text(x + 12, yy - 0.8, "Circuit breaker (VCB / ACB / MCCB)", h=2.0)
    yy -= 8
    isolator(c, x + 4, yy); c.text(x + 12, yy - 0.8, "Isolator", h=2.0)
    yy -= 8
    ct(c, x + 4, yy); c.line(x - 1, yy, x + 9, yy); c.text(x + 12, yy - 0.8, "Current transformer (core detail in label)", h=2.0)
    yy -= 8
    pt(c, x + 4, yy, r=2.4); c.text(x + 12, yy - 0.8, "Voltage transformer", h=2.0)
    yy -= 8
    c.line(x, yy, x + 8, yy, col="r", dash=True); c.text(x + 12, yy - 0.8, "CT / PT secondary and trip circuit", h=2.0)
    yy -= 7
    c.rect(x, yy - 2, 8, 4.5, lw=0.4, col="r", fill="#ffffff"); c.text(x + 12, yy - 0.8, "Protection relay (IEEE C37.2 device no.)", h=2.0)
    yy -= 8
    c.line(x, yy, x + 8, yy, col="b", dash=True); c.text(x + 12, yy - 0.8, "Metering circuit", h=2.0)
    yy -= 8
    ground(c, x + 4, yy + 3); c.text(x + 12, yy - 0.8, "Earth", h=2.0)
    return yy


def notes(c, x, y, items, wrap=62):
    c.text(x, y, "NOTES", h=2.8, bold=True)
    yy = y - 5.5
    for it in items:
        words, line, lines = it.split(), "", []
        for wd in words:
            if len(line) + len(wd) + 1 > wrap:
                lines.append(line); line = wd
            else:
                line = (line + " " + wd).strip()
        lines.append(line)
        for j, ln in enumerate(lines):
            c.text(x + (0 if j == 0 else 4), yy, ln, h=2.0); yy -= 3.2
        yy -= 0.8
    return yy


# ---------------------------------------------------------------- numbers from workbook
RS = lambda a: V("Relay_Settings", a)
CTV = lambda a: V("CT_Sizing", a)
FLV = lambda a: V("Fault_Level", a)
ratio = lambda r: CTV(f"I{r}").replace(" A", "")
PTR = lambda r: V("PT_Selection", f"F{r}")


def idmt_lines(rr, name, prefix="51"):
    return [f"{prefix}: {n(RS(f'H{rr}'))} A (PS {RS(f'G{rr}'):.2f}), SI, TMS {RS(f'N{rr}'):.3f}"]


# =====================================================================
# SLD 01  33 kV bay + T1 protection
# =====================================================================
def sld1():
    c = Canvas(); frame(c, 1, "33 kV BAY AND POWER TRANSFORMER T1 PROTECTION",
                       "33 kV incomer, 33/11 kV 10 MVA transformer, differential, REF and backup protection")
    x0 = 140
    # incoming line
    c.text(x0, 283, "33 kV INCOMING LINE (FROM GRID SUBSTATION)", h=2.8, anchor="center", bold=True)
    arrow_dn(c, x0, 276)
    c.line(x0, 276, x0, 265.5)
    isolator(c, x0, 262)
    c.text(x0 - 5, 262, "Q1  33 kV isolator", h=2.2, anchor="right")
    c.line(x0, 259, x0, 185)
    ct(c, x0, 250); c.text(x0 - 5, 252, f"CT-1  {ratio(6)} A  5P20", h=2.2, anchor="right")
    c.text(x0 - 5, 248.4, "(50/51, 50N/51N)", h=2.0, anchor="right", col="g")
    # PT-1 tap
    c.dot(x0, 242); c.line(x0, 242, x0 - 28, 242); c.line(x0 - 28, 242, x0 - 28, 236)
    pt(c, x0 - 28, 231.5)
    c.line(x0 - 28, 226, x0 - 28, 224); ground(c, x0 - 28, 224)
    c.text(x0 - 33, 233, "PT-1", h=2.2, anchor="right", bold=True)
    c.text(x0 - 33, 229.5, PTR(5).replace(" V", "") + " V", h=2.0, anchor="right")
    c.text(x0 - 33, 226.3, "W1 0.2 metering | W2 3P", h=2.0, anchor="right")
    # CB-1
    breaker(c, x0, 222); c.text(x0 + 5, 229.0, "CB-1  33 kV VCB", h=2.2, bold=True)
    c.text(x0 + 5, 225.8, f"Isc {FLV('E10'):.2f} kA, min rating {FLV('G10'):.0f} kA", h=2.0)
    ct(c, x0, 206); c.text(x0 + 5, 207.5, f"CT-2  {ratio(15)} A  PS (87T)", h=2.2)
    # transformer
    top, bot = transformer(c, x0, 170, r=9, gap=12)
    c.rect(x0 - 24, 151, 48, 41, lw=0.35, col="g", dash=True)
    c.text(x0 - 22, 186, "T1 TANK", h=1.8, col="g")
    c.text(x0 + 12, 177, "T1", h=3.0, bold=True)
    # trafo label on left
    c.text(105, 186.5, "T1  33/11 kV  10 MVA  Dyn11", h=2.4, anchor="right", bold=True)
    c.text(105, 182.8, "Z = 8 %, ONAN, OLTC +/- 10 %", h=2.1, anchor="right")
    # LV side
    c.line(x0, 158, x0, 128)
    ct(c, x0, 145)
    c.text(x0 + 4, 148.6, "", h=2.0)
    c.text(x0 - 5, 141.5, f"CT-4 / CT-4R  {ratio(16)} A", h=2.0, anchor="right")
    c.text(x0 - 5, 138.5, "PS cores (87T / 64R), fitted", h=2.0, anchor="right", col="g")
    c.text(x0 - 5, 135.7, "in 11 kV incomer panel", h=2.0, anchor="right", col="g")
    arrow_dn(c, x0, 124)
    c.text(x0, 119, "TO 11 kV INCOMER PANEL, CB-2 (SHEET 2)", h=2.4, anchor="center", bold=True)
    # neutral and NER
    nx, ny = x0 + 5.8, 164 - 6.9
    c.line(nx, ny, 200, ny)
    c.line(200, ny, 200, 147.2)
    ct(c, 200, 145)
    c.line(200, 142.8, 200, 133)
    c.rect(198.2, 121, 3.6, 12, lw=0.5)
    c.line(200, 121, 200, 118.5); ground(c, 200, 118.5)
    c.text(205, 128, "NER", h=2.4, bold=True); c.text(205, 124.6, f"limits EF to {n(V('Design_Basis', 'B16'))} A", h=2.0)
    c.text(205, 160.5, "Neutral CT-7", h=2.0); c.text(205, 157.9, f"{ratio(18)} A PS", h=2.0)
    # relays
    ht = relay(c, 175, 238, 118, [
        "R-H   50/51 + 50N/51N   33 kV INCOMER",
        f"51 : {n(RS('H9'))} A (PS {RS('G9'):.2f}), SI, TMS {RS('N9'):.3f}  ({RS('O9'):.2f} s @ {n(RS('I9'))} A, 11 kV fault)",
        f"50 : I>> {n(RS('P9'))} A, instantaneous",
        f"51N: {n(RS('H17'))} A (PS {RS('G17'):.2f}), SI, TMS {RS('N17'):.3f}  (33 kV earth faults only)",
        "TRIP: CB-1"])
    c.line(x0 + 2.1, 250, 175, 250, col="r", dash=True)
    # 86
    relay(c, 205, 214, 88, ["86  LOCKOUT RELAY (hand reset)", "Trips CB-1 and CB-2 on 87T, 64R, 51G,", "63, 63P, 49. Blocks closing."])
    c.line(205, 222, x0 + 2.5, 222, col="r", dash=True); arrow_rt(c, x0 + 2.5 + 4, 222)
    # mechanical devices
    mech = [("63", "Buchholz: alarm / trip", 192), ("63P", "Pressure relief: trip", 185), ("49", "WTI / OTI: alarm / trip", 178), ("71", "Oil level: alarm", 171)]
    for dv, tx, yy in mech:
        c.rect(175, yy, 62, 6, lw=0.4, col="r", fill="#ffffff")
        c.text(176.5, yy + 1.8, f"{dv}  {tx}", h=2.0)
        c.line(175, yy + 3, x0 + 24, yy + 3, col="r", dash=True)
    # 87T
    ht = relay(c, 18, 156, 78, [
        "R-T   87T   TRANSFORMER DIFFERENTIAL",
        f"Is1 {RS('B28'):.2f} pu, slope {RS('B30'):.0f} / {RS('B31'):.0f} %, breakpoint {RS('B32'):.1f} pu",
        f"I>> {RS('B35'):.0f} pu, 2nd harm {RS('B38'):.0f} %, 5th harm {RS('B39'):.0f} %",
        f"Relay current: HV {RS('B23'):.3f} A, LV {RS('B26'):.3f} A (matched)",
        "TRIP: 86"])
    c.line(x0 - 2.1, 206, 108, 206, col="r", dash=True); c.line(108, 206, 108, 171, col="r", dash=True); c.line(108, 171, 96, 171, col="r", dash=True)
    c.line(x0 - 2.1, 145, 108, 145, col="r", dash=True); c.line(108, 145, 108, 161, col="r", dash=True); c.line(108, 161, 96, 161, col="r", dash=True)
    c.text(110, 207.5, "CT-2 secondary", h=1.8, col="g")
    # REF
    relay(c, 158, 132, 34, ["R-REF  64R", f"Is {RS('B50'):.2f} A", f"Rs {n(RS('B51'))} ohm", f"Vs {RS('B49'):.1f} V"], h=2.0, lead=3.0)
    c.line(x0 + 2.1, 145, 158, 145, col="r", dash=True); c.line(197.9, 145, 192, 145, col="r", dash=True)
    # 51G
    relay(c, 212, 133, 66, ["R-N   51G  (NER backup)",
                            f"{n(RS('H16'))} A (PS {RS('G16'):.2f}), SI, TMS {RS('N16'):.3f}",
                            f"t = {RS('O16'):.2f} s @ {n(V('Design_Basis', 'B16'))} A", "TRIP: CB-1 + CB-2"], h=2.0, lead=3.0)
    c.line(202.1, 145, 212, 145, col="r", dash=True)
    legend(c, 18, 130)
    notes(c, 112, 104, [
        "CT, PT and relay values come from Protection_Metering_Calcs.xlsx (CT_Sizing, Relay_Settings).",
        "The 33 kV 51N cannot see 11 kV earth faults: the delta winding blocks zero-sequence current. The 11 kV incomer 51N and NER 51G cover them.",
        "87T and 64R use dedicated PS cores. REF is high impedance, CT-4R and CT-7 ratios are matched.",
    ], wrap=68)
    return c


# =====================================================================
# SLD 02  11 kV switchboard
# =====================================================================
def sld2():
    c = Canvas(); frame(c, 2, "11 kV SWITCHBOARD PROTECTION",
                       "Incomer, four outgoing feeders, station transformer feeder, bus PT")
    by = 168
    c.line(30, by, 398, by, lw=1.8)
    c.text(75, by + 3, f"11 kV BUS  (Isc {FLV('E11'):.2f} kA, min breaker rating {FLV('G11'):.0f} kA)", h=2.4, bold=True)
    # incomer
    xi = 62
    c.text(xi, 283, "FROM T1 11 kV TERMINALS (SHEET 1)", h=2.4, anchor="center", bold=True)
    arrow_dn(c, xi, 276); c.line(xi, 276, xi, by)
    ct(c, xi, 262)
    c.text(xi + 5, 248.2, f"CT-3 / CT-4 / CT-4R / MCT-2  {ratio(7)} A", h=2.0)
    c.text(xi + 5, 245.3, "cores: 5P20 | PS 87T | PS REF | 0.5S", h=2.0, col="g")
    breaker(c, xi, 235); c.text(xi + 5, 237.5, "CB-2  11 kV VCB (incomer)", h=2.2, bold=True)
    relay(c, 85, 252, 118, [
        "R-I   50/51 + 50N/51N   11 kV INCOMER",
        f"51 : {n(RS('H8'))} A (PS {RS('G8'):.2f}), SI, TMS {RS('N8'):.3f}  ({RS('O8'):.2f} s @ {n(RS('I8'))} A)",
        "50 : disabled to keep selectivity with feeders",
        f"51N: {n(RS('H15'))} A (PS {RS('G15'):.2f}), SI, TMS {RS('N15'):.3f}  ({RS('O15'):.2f} s @ {n(RS('I15'))} A)",
        "TRIP: CB-2"], h=2.1)
    c.line(xi + 2.1, 262, 85, 262, col="r", dash=True)
    c.text(xi + 5, 229.0, "Also at this panel: 87T and 64R inputs from CT-4 / CT-4R (see sheet 1),", h=2.0, col="g")
    c.text(xi + 5, 226.0, "trip via 86 to CB-2.", h=2.0, col="g")
    # PT-2
    xp = 380
    c.dot(xp, by); c.line(xp, by, xp, 196)
    pt(c, xp, 190.5)
    c.line(xp, 185, xp, 183); ground(c, xp, 183)
    c.text(xp - 6, 194, "PT-2", h=2.2, anchor="right", bold=True)
    c.text(xp - 6, 190.8, PTR(7).replace(" V", "") + " V", h=2.0, anchor="right")
    c.text(xp - 6, 187.8, "W1 0.5 | W2 3P | W3 6P (open delta)", h=2.0, anchor="right")
    relay(c, 318, 205, 80, ["R-V   59N   NEUTRAL VOLTAGE DISPLACEMENT", "Input: PT-2 W3 (open delta)", "Delay above 51N chain. TRIP / ALARM: CB-2"], h=2.0)
    c.line(xp, 196, xp, 207, col="r", dash=True)
    # feeders
    fx = [115, 170, 225, 280, 335]
    names = ["FEEDER 1", "FEEDER 2", "FEEDER 3", "FEEDER 4", "STATION Tx"]
    for i, x in enumerate(fx):
        st = (i == 4)
        c.dot(x, by); c.line(x, by, x, 100)
        breaker(c, x, 150); c.text(x + 4, 152, f"CB-F{i + 1}" if not st else "CB-ST", h=2.0, bold=True)
        ct(c, x, 138); ct(c, x, 128, r=1.8)
        rr = 7 if st else 6
        ctr = 9 if st else 8
        lines = [f"R-{'S' if st else 'F'}  50/51 + 50N/51N",
                 f"CT-{'6' if st else '5'} {ratio(ctr)} A | CT-9 CBCT {ratio(10)} A",
                 f"51 : {n(RS(f'H{rr}'))} A, SI, TMS {RS(f'N{rr}'):.3f}",
                 f"50 : I>> {n(RS(f'P{rr}'))} A",
                 f"51N: {n(RS('H14'))} A, SI, TMS {RS('N14'):.3f}",
                 f"TRIP: CB-{'ST' if st else f'F{i + 1}'}"]
        relay(c, x + 5, 124, 47, lines, h=1.9, lead=3.0, pad=1.4)
        c.line(x + 2.1, 138, x + 5, 138, col="r", dash=True)
        c.line(x + 1.8, 128, x + 5, 128, col="r", dash=True)
        arrow_dn(c, x, 92)
        if st:
            c.text(x, 87, "TO STATION Tx T2", h=2.0, anchor="center", bold=True)
            c.text(x, 84, "11/0.415 kV (SHEET 3)", h=2.0, anchor="center")
        else:
            c.text(x, 87, f"11 kV {names[i]}", h=2.0, anchor="center", bold=True)
            c.text(x, 84, f"{V('Design_Basis', 'B19'):.1f} MVA, {FLV('B17'):.0f} A", h=2.0, anchor="center")
    notes(c, 18, 70, [
        "Grading at an 11 kV fault: feeders (and station Tx feeder) clear first, then the 11 kV incomer, then the 33 kV incomer (sheet 1). Margins are in Coordination sheet.",
        f"Worst-case backup clearing at 33 kV for a bus fault: {V('Coordination', 'F25'):.2f} s. For an 11 kV earth fault, NER 51G: {V('Coordination', 'F26'):.2f} s.",
        "Each feeder has a phase CT and a core-balance CT for earth fault. Metering core MCT-3 shares the feeder CT (sheet 4).",
    ], wrap=95)
    return c


# =====================================================================
# SLD 03  LV system
# =====================================================================
def sld3():
    c = Canvas(); frame(c, 3, "STATION TRANSFORMER AND 415 V PROTECTION",
                       "11/0.415 kV station transformer, LV incomer ACB (LSIG), outgoing MCCBs")
    x0 = 120
    c.text(x0, 283, "FROM 11 kV STATION Tx FEEDER CB-ST (SHEET 2)", h=2.4, anchor="center", bold=True)
    arrow_dn(c, x0, 276); c.line(x0, 276, x0, 259)
    top, bot = transformer(c, x0, 247, r=9, gap=12)
    c.text(x0 + 13, 252, "T2  11/0.415 kV  250 kVA  Dyn11", h=2.4, bold=True)
    c.text(x0 + 13, 248.5, f"Z = {V('Design_Basis', 'B21'):.1f} %, HV protection: 11 kV feeder R-S", h=2.1)
    c.text(x0 + 13, 245.2, "WTI contacts (49): alarm and trip", h=2.1)
    # neutral earth
    nx, ny = x0 + 5.8, 247 - 6 - 6.9
    c.line(nx, ny, x0 + 28, ny); c.line(x0 + 28, ny, x0 + 28, 232); ground(c, x0 + 28, 232)
    c.text(x0 + 32, 233, "Solid LV neutral earth", h=2.0)
    c.line(x0, 232, x0, 172)
    ct(c, x0, 220, col="b"); c.text(x0 - 5, 221.5, f"MCT-5  {CTV('J27').replace(' A', '')} A  0.5S", h=2.2, anchor="right", col="b")
    c.text(x0 - 5, 218.3, "(CT-operated metering)", h=2.0, anchor="right", col="g")
    c.circle(x0 + 34, 212, 4.0, lw=0.45, col="b"); c.text(x0 + 34, 211.3, "kWh", h=1.8, anchor="center", col="b")
    c.line(x0 + 2.1, 220, x0 + 34, 220, col="b", dash=True); c.line(x0 + 34, 220, x0 + 34, 216, col="b", dash=True)
    c.text(x0 + 40, 213, "M-8  MFM 0.5S", h=2.0, col="b", bold=True)
    c.text(x0 + 40, 209.8, "kWh, kVAh, V, I, PF, THD", h=1.9, col="b")
    breaker(c, x0, 198)
    c.text(x0 - 5, 199.5, f"ACB  {n(V('Design_Basis', 'B23'))} A", h=2.2, anchor="right", bold=True)
    c.text(x0 - 5, 196.3, f"Icu min {FLV('G12'):.0f} kA", h=2.0, anchor="right")
    relay(c, x0 + 40, 180, 88, [
        "LSIG TRIP UNIT   LV INCOMER ACB",
        f"L : Ir {n(RS('B63'))} A ({RS('B62'):.2f} x In), tr {n(RS('B64'))} s @ 6 x Ir",
        f"S : Isd {n(RS('B65'))} A, tsd {RS('B66'):.2f} s",
        "I : OFF (selectivity with MCCBs)",
        f"G : Ig {n(RS('B68'))} A, tg {RS('B69'):.2f} s",
        "TRIP: ACB"], h=2.1, lead=3.2)
    c.line(x0 + 2.5, 198, x0 + 40, 198, col="r", dash=True)
    # bus
    by = 170
    c.line(40, by, 215, by, lw=1.8)
    c.text(42, by + 3, f"415 V BUS  (Isc {FLV('E12'):.2f} kA)", h=2.4, bold=True)
    c.dot(x0, by)
    fx = [60, 95, 150, 185]
    for i, x in enumerate(fx):
        c.dot(x, by); c.line(x, by, x, 105)
        breaker(c, x, 152, s=4.2)
        c.text(x + 3.5, 153.5, f"MCCB-{i + 1}", h=1.9, bold=True)
        c.text(x + 3.5, 150.4, "In per load", h=1.8, col="g")
        arrow_dn(c, x, 106)
        c.text(x, 101, f"LV OUTGOING {i + 1}", h=1.9, anchor="center", bold=True)
        c.text(x, 98.3, "(per load schedule)", h=1.8, anchor="center", col="g")
    relay(c, 228, 140, 104, [
        "LV OUTGOING MCCBs",
        f"Largest MCCB {n(V('Design_Basis', 'B24'))} A, instantaneous Im {n(RS('B73'))} A",
        f"Breaking capacity at least {FLV('G12'):.0f} kA (bus fault {FLV('E12'):.2f} kA)",
        f"Discrimination: ACB tsd {RS('B66'):.2f} s vs MCCB {V('Design_Basis', 'B30') * 1000:.0f} ms clearing"], h=2.0, lead=3.1, col="r")
    notes(c, 18, 82, [
        f"Grading for a 415 V fault: ACB (tsd {V('Coordination', 'F13'):.2f} s) clears first. Station Tx feeder R-S backs up at {V('Coordination', 'F14'):.2f} s (margin {V('Coordination', 'H14'):.2f} s).",
        "The 11 kV incomer and 33 kV incomer see this fault below their pickup, so they do not operate (Coordination sheet, scenario B).",
        "ACB breaking capacity is the calculated minimum standard rating. Choose the next higher rating if the project specification requires it.",
    ], wrap=100)
    return c


# =====================================================================
# SLD 04  Metering overall
# =====================================================================
def sld4():
    c = Canvas(); frame(c, 4, "OVERALL METERING SINGLE LINE DIAGRAM",
                       "Revenue, check, incomer, feeder and LV metering points with CT / PT data")
    x0 = 40
    c.text(x0, 283, "33 kV INCOMER", h=2.6, anchor="center", bold=True)
    arrow_dn(c, x0, 276); c.line(x0, 276, x0, 232)
    ct(c, x0, 262, col="b"); c.text(x0 - 4, 263.5, f"MCT-1 {ratio(6)} A", h=2.0, anchor="right", col="b")
    c.text(x0 - 4, 260.6, "0.2S", h=2.0, anchor="right", col="b")
    c.dot(x0, 248); c.line(x0, 248, x0 + 14, 248); c.line(x0 + 14, 248, x0 + 14, 246.7); pt(c, x0 + 14, 243, r=2.4)
    c.line(x0 + 14, 239.3, x0 + 14, 238); ground(c, x0 + 14, 238)
    c.text(x0 + 23, 242, "PT-1 W1 0.2", h=1.9, col="b")
    for j, (tg, lbl, yy) in enumerate([("M-1", "Main 0.2S", 266), ("M-1C", "Check 0.2S", 254)]):
        c.circle(x0 + 24, yy, 4.2, lw=0.45, col="b"); c.text(x0 + 24, yy - 0.8, "kWh", h=1.8, anchor="center", col="b")
        c.text(x0 + 30, yy + 0.6, tg, h=2.2, bold=True, col="b"); c.text(x0 + 30, yy - 2.2, lbl, h=1.9, col="b")
        c.line(x0 + 2.1 if j == 0 else x0 + 8, yy, x0 + 19.8, yy, col="b", dash=True)
    c.line(x0 + 8, 262, x0 + 8, 254, col="b", dash=True)
    c.line(x0 + 17.0, 243, x0 + 19.5, 243, col="b", dash=True); c.line(x0 + 19.5, 243, x0 + 19.5, 254, col="b", dash=True)
    breaker(c, x0, 228); c.text(x0 + 4, 229.5, "CB-1", h=2.0, bold=True)
    top, bot = transformer(c, x0, 208, r=8, gap=10.5)
    c.text(x0 + 11, 212, "T1  33/11 kV  10 MVA", h=2.0, bold=True)
    c.line(x0, 197, x0, 150)
    by = 150
    ct(c, x0, 175, col="b"); c.text(x0 + 4, 176.5, f"MCT-2 {ratio(7)} A  0.5S", h=2.0, col="b")
    c.circle(x0 + 38, 168, 3.6, lw=0.45, col="b"); c.text(x0 + 38, 167.4, "kWh", h=1.7, anchor="center", col="b")
    c.line(x0 + 2.1, 175, x0 + 38, 175, col="b", dash=True); c.line(x0 + 38, 175, x0 + 38, 171.6, col="b", dash=True)
    c.text(x0 + 43, 168.5, "M-2 incomer", h=2.0, bold=True, col="b")
    breaker(c, x0, 160, s=4.2); c.text(x0 + 3.5, 161, "CB-2", h=1.9, bold=True)
    c.line(25, by, 200, by, lw=1.8)
    c.text(47, by + 3, "11 kV BUS", h=2.2, bold=True)
    fx = [58, 88, 118, 148, 178]
    for i, x in enumerate(fx):
        st = i == 4
        c.dot(x, by); c.line(x, by, x, 98 if not st else 98)
        breaker(c, x, 138, s=4.2)
        ctr = 26 if st else 25
        ct(c, x, 126, col="b"); c.text(x - 3.5, 127.5, f"MCT-{4 if st else 3}", h=1.8, anchor="right", col="b")
        c.text(x - 3.5, 124.7, f"{CTV(f'J{ctr}').replace(' A', '')}", h=1.8, anchor="right", col="b")
        c.circle(x + 11, 116, 3.4, lw=0.45, col="b"); c.text(x + 11, 115.4, "kWh", h=1.6, anchor="center", col="b")
        c.line(x + 2.1, 126, x + 11, 126, col="b", dash=True); c.line(x + 11, 126, x + 11, 119.4, col="b", dash=True)
        c.text(x + 11, 109.5, f"M-{7 if st else i + 3}", h=2.0, anchor="center", bold=True, col="b")
        if not st:
            c.text(x, 94, f"FDR {i + 1}", h=1.9, anchor="center", bold=True)
            arrow_dn(c, x, 98)
    # station tx chain
    xs = fx[4]
    top, bot = transformer(c, xs, 80, r=6.5, gap=8.5)
    c.text(xs + 9, 82, "T2 11/0.415 kV", h=1.9, bold=True); c.text(xs + 9, 79.3, "250 kVA", h=1.9)
    c.line(xs, 73.5 - 3, xs, 40)
    c.line(xs, 90, xs, 86.5)
    ct(c, xs, 63, col="b"); c.text(xs + 3, 64.5, f"MCT-5 {CTV('J27').replace(' A', '')} A 0.5S", h=1.8, col="b")
    c.circle(xs - 16, 56, 3.4, lw=0.45, col="b"); c.text(xs - 16, 55.4, "kWh", h=1.6, anchor="center", col="b")
    c.line(xs - 2.1, 63, xs - 16, 63, col="b", dash=True); c.line(xs - 16, 63, xs - 16, 59.4, col="b", dash=True)
    c.text(xs - 16, 49.5, "M-8 LV incomer", h=1.9, anchor="center", bold=True, col="b")
    breaker(c, xs, 50, s=4.2); c.text(xs + 4, 51, "ACB", h=1.8, bold=True)
    c.line(xs - 24, 40, xs + 24, 40, lw=1.8); c.text(xs - 24, 42.5, "415 V BUS", h=1.9, bold=True)
    # PT-2
    c.line(200, by, 206, by); c.line(206, by, 206, 138)
    pt(c, 206, 132, r=2.6); c.line(206, 127, 206, 125); ground(c, 206, 125)
    c.text(209, 134, "PT-2 W1 0.5", h=1.9, col="b"); c.text(209, 131, "11 kV meters M-2 to M-7", h=1.8, col="b")
    # table
    tx, ty = 222, 279
    cw = [15, 38, 17, 22, 17, 44]
    heads = ["Tag", "Location", "Meter", "CT ratio", "CT class", "PT ratio"]
    c.text(tx, ty + 0.5, "METERING SCHEDULE (linked to Metering_Schedule sheet)", h=2.4, bold=True)
    yy = ty - 3
    rowh = 8
    xx = tx
    c.rect(tx, yy - rowh, sum(cw), rowh, lw=0.4, fill="#d9e2f3")
    for w, hd in zip(cw, heads):
        c.text(xx + 1, yy - 5.2, hd, h=1.9, bold=True); xx += w
    for r in range(5, 14):
        yy -= rowh
        c.rect(tx, yy - rowh, sum(cw), rowh, lw=0.3)
        vals = [V("Metering_Schedule", f"A{r}"), V("Metering_Schedule", f"B{r}"), V("Metering_Schedule", f"D{r}"),
                V("Metering_Schedule", f"F{r}").replace(" A", ""), V("Metering_Schedule", f"G{r}"),
                (V("Metering_Schedule", f"K{r}") or "n/a").replace(" V", "") + (" V" if V("Metering_Schedule", f"K{r}") != "n/a" else "")]
        xx = tx
        for w, v in zip(cw, vals):
            c.text(xx + 1, yy - 5.2, str(v), h=1.7); xx += w
    tbl_bottom = yy - rowh
    notes(c, 222, tbl_bottom - 8, [
        "Metering cores are separate from protection cores and share the primary of the bay CT (multi-core CT).",
        "Each metering CT burden is checked in CT_Sizing (Table C). All metering CTs load between 25 and 100 % of rated burden.",
        "Main and check meters at the 33 kV point follow common revenue practice. Confirm the exact requirement and wiring with the utility.",
        "CT secondaries must be shorted at the test terminal block before any meter is removed.",
        "LV metering is CT-operated with direct 415 V voltage connection (no LV PT).",
    ], wrap=78)
    return c


if __name__ == "__main__":
    for i, fn in enumerate([sld1, sld2, sld3, sld4], start=1):
        c = fn()
        nm = {1: "SLD_01_33kV_Protection", 2: "SLD_02_11kV_Protection", 3: "SLD_03_LV_Protection", 4: "SLD_04_Metering_Overall"}[i]
        c.to_mpl(f"{OUTD}/{nm}.pdf", f"{IMGD}/{nm}.png")
        c.to_dxf(f"{OUTD}/{nm}.dxf")
        print("drawn", nm)
