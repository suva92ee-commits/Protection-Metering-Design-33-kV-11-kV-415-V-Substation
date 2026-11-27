# Protection & Metering Design: 33 kV / 11 kV / 415 V Substation

A protection and metering design for a small substation, from the 33 kV incoming line down to the 415 V board. It has 4 single line diagrams (SLDs) and an Excel workbook with all the calculations behind them.

> **Note:** This is an educational / portfolio project. The system data (fault level, transformer sizes, loads) are **assumed typical values**, not from a real site. Not for construction.

## What does this project do?

When a fault (short circuit) happens, the right breaker must open **fast**, and **only the faulty part** should switch off. This is **protection**. The energy flowing through each point is also measured for billing. This is **metering**.

This project decides:
- which **relays** are needed and what **settings** they get
- which **CT / PT** (current / voltage transformer) feeds each relay and meter
- that the breakers open in the **right order**

## The system

```
      33 kV grid
          |
       [CB-1]  -- CT, PT, revenue meters
          |
        (T1)  33/11 kV, 10 MVA -- NER -- earth
          |
       [CB-2]
 ===== 11 kV bus =====
   |    |    |    |     |
  F1   F2   F3   F4   Station Tx (11/0.415 kV, 250 kVA)
                          |
                        [ACB]
                ===== 415 V bus =====
```

| Item | Assumed value |
|------|---------------|
| Grid fault level (33 kV) | 500 MVA |
| Transformer T1 | 10 MVA, Dyn11, 8 % impedance |
| 11 kV earth fault limit (NER) | 300 A |
| 11 kV feeders | 4 feeders, 2 MVA each |
| Station transformer | 250 kVA |

## Files

| File | What it is |
|------|-----------|
| `drawings/SLD_Complete_Set.pdf` | All 4 drawings in one PDF |
| `drawings/SLD_01` to `SLD_04` | Individual drawings (.pdf and .dxf) |
| `calculations/Protection_Metering_Calcs.xlsx` | All calculations (9 sheets) |
| `docs/` | Design basis and protection philosophy |
| `images/` | PNG previews and time-current curves |
| `scripts/` | Python code that builds the workbook and drawings |

**The 4 drawings:**
1. 33 kV bay and transformer protection
2. 11 kV switchboard protection
3. Station transformer and 415 V protection
4. Overall metering diagram with meter list

## Quick start

1. Open `drawings/SLD_Complete_Set.pdf` to see the design.
2. Open the Excel workbook. Every number on the drawings comes from here.
3. To test another case, change a **blue cell on yellow background** in the `Design_Basis` sheet. All other sheets recalculate.

## Main results

| Bus | Fault current | Min. breaker rating |
|-----|---------------|---------------------|
| 33 kV | 8.75 kA | 16 kA |
| 11 kV | 5.25 kA | 16 kA |
| 415 V | 7.32 kA | 10 kA |

| CT location | Ratio |
|-------------|-------|
| 33 kV incomer | 200/1 A |
| 11 kV incomer | 600/1 A |
| 11 kV feeders | 150/1 A |
| Station transformer feeder | 30/1 A |
| LV incomer (metering) | 400/1 A |

**Do the breakers open in the right order?** Yes. For a short circuit on an 11 kV feeder:

| Order | Relay | Opens after |
|-------|-------|-------------|
| 1st | Feeder | 0.18 s |
| 2nd (backup) | 11 kV incomer | 0.57 s |
| 3rd (backup) | 33 kV incomer | 0.89 s |

Each backup waits at least 0.3 s longer than the relay below it. All 44 automatic checks in the workbook pass.

## Things worth knowing

- The 33 kV earth fault relay cannot see 11 kV earth faults, because the transformer's delta winding blocks that current. A relay on the 11 kV incomer and one on the transformer neutral cover them.
- The station transformer feeder CT was first 15/1 A, but a check showed it would saturate at the instantaneous setting. It was changed to 30/1 A.

## Short glossary

| Term | Meaning |
|------|---------|
| SLD | Single line diagram |
| CT / PT | Current / voltage transformer. Gives relays and meters a small copy of the large value |
| Relay | Device that opens a breaker when it sees a fault |
| 50/51 | Overcurrent protection. 50N/51N is the earth fault version |
| 87T | Transformer differential protection |
| 64R | Restricted earth fault protection |
| NER | Resistor that limits earth fault current |
| Grading | Setting relays so the one nearest the fault opens first |

## Limitations

- Simple fault calculation (no cable impedance or motor contribution)
- Feeder instantaneous settings need real cable data
- Settings are design values, not site settings
- Standards (IEEE C37.2, IEC 60255, IS 2705, IS 3156, IS 14697) are for reference. Check clause numbers before quoting them

## Author
Suvadeep Mallik, B.Tech Electrical Engineering (MAKAUT)
