import openpyxl, numpy as np
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
wb = openpyxl.load_workbook("/home/claude/protection-metering-slds/calculations/Protection_Metering_Calcs.xlsx", data_only=True)
R = wb["Relay_Settings"]; F = wb["Fault_Level"]; D = wb["Design_Basis"]
k, a = 0.14, 0.02
def curve(pick, tms, lo, hi, n=200):
    I = np.logspace(np.log10(max(lo, pick*1.05)), np.log10(hi), n)
    return I, tms*k/((I/pick)**a - 1)
Isc11 = F["F11"].value; ILV11 = F["B21"].value; ner = D["B16"].value
cols = {"R-F": "#1b9e77", "R-S": "#d95f02", "R-I": "#7570b3", "R-H": "#e7298a"}
fig, ax = plt.subplots(1, 2, figsize=(15, 6.2))
a1 = ax[0]
spec = [("R-F", 6, 1.0, "11 kV feeder 51"), ("R-S", 7, 1.0, "Station Tx feeder 51"), ("R-I", 8, 1.0, "11 kV incomer 51"), ("R-H", 9, 3.0, "33 kV incomer 51 (referred to 11 kV)")]
for tag, r, mult, lab in spec:
    pick = R[f"H{r}"].value*mult; tms = R[f"N{r}"].value
    I, t = curve(pick, tms, 20, 9000)
    a1.plot(I, t, color=cols[tag], lw=2, label=f"{tag} {lab}: {R[f'H{r}'].value:.0f} A, TMS {tms:.3f}")
    inst = R[f"P{r}"].value
    if isinstance(inst, (int, float)):
        I2 = inst*mult
        a1.plot([I2, I2], [0.02, tms*k/((I2/pick)**a-1)], color=cols[tag], lw=1.4, ls="--")
a1.axvline(Isc11, color="k", lw=1); a1.text(Isc11/1.04, 55, f"11 kV bus fault {Isc11:,.0f} A", fontsize=8, ha="right")
a1.axvline(ILV11, color="grey", lw=1, ls=":"); a1.text(ILV11/1.04, 55, f"415 V fault, reflected {ILV11:,.0f} A", fontsize=8, color="dimgrey", ha="right")
a1.set_xscale("log"); a1.set_yscale("log"); a1.set_xlim(20, 9000); a1.set_ylim(0.02, 100)
a1.set_xlabel("Current at 11 kV (A)"); a1.set_ylabel("Operating time (s)")
a1.set_title("Phase overcurrent grading (IEC Standard Inverse)"); a1.grid(True, which="both", alpha=0.25); a1.legend(fontsize=8, loc="lower left", framealpha=0.95)
a2 = ax[1]
ef = [("R-EF-F", 14, "#1b9e77", "11 kV feeder 51N"), ("R-EF-I", 15, "#7570b3", "11 kV incomer 51N"), ("R-EF-N", 16, "#e7298a", "NER 51G")]
for tag, r, c, lab in ef:
    pick = R[f"H{r}"].value; tms = R[f"N{r}"].value
    I, t = curve(pick, tms, 20, 3000)
    a2.plot(I, t, color=c, lw=2, label=f"{tag} {lab}: {pick:.0f} A, TMS {tms:.3f}")
a2.axvline(ner, color="k", lw=1); a2.text(ner/1.04, 55, f"NER-limited fault {ner:.0f} A", fontsize=8, ha="right")
a2.set_xscale("log"); a2.set_yscale("log"); a2.set_xlim(20, 3000); a2.set_ylim(0.05, 100)
a2.set_xlabel("Earth fault current (A)"); a2.set_ylabel("Operating time (s)")
a2.set_title("Earth fault grading, 11 kV (NER-limited)"); a2.grid(True, which="both", alpha=0.25); a2.legend(fontsize=8, loc="lower left", framealpha=0.95)
fig.suptitle("Time-current curves from Relay_Settings (design values, assumed system data)", fontsize=11)
fig.tight_layout()
fig.savefig("/home/claude/protection-metering-slds/images/TCC_Grading_Curves.png", dpi=140)
print("ok")
