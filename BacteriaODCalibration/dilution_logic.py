from datetime import date
import io
import openpyxl


EXCEL_FILENAME = "BacteriaODCalibration.xlsx"
CALIBRATION_SHEET = "insert od"
RESULTS_SHEET = "expirement results"


def load_strains(excel_path: str = EXCEL_FILENAME) -> list[dict]:
    """Load bacterial strains and calibration parameters from the 'insert od' sheet."""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb[CALIBRATION_SHEET]

    strains = []
    for row in range(2, ws.max_row + 1):
        name = ws.cell(row, 1).value
        if not name:
            continue

        del_exp = ws.cell(row, 2).value
        cfu_100ul = ws.cell(row, 3).value
        bact_per_ml = ws.cell(row, 4).value
        test_od = ws.cell(row, 5).value
        wanted_od = ws.cell(row, 6).value

        # Compute Bact/mL and Wanted OD if formula cache is empty
        if del_exp is not None and cfu_100ul not in (None, "", "SMEAR"):
            bact_per_ml = float(cfu_100ul) * (10 ** (float(del_exp) + 1))
            if test_od is not None and bact_per_ml > 0:
                wanted_od = (10**6 / bact_per_ml) * float(test_od)

        is_calibrated = all(
            val is not None and val != ""
            for val in (del_exp, cfu_100ul, test_od, bact_per_ml, wanted_od)
        )

        strains.append(
            {
                "name": str(name).strip(),
                "del_exp": del_exp,
                "cfu_100ul": cfu_100ul,
                "bact_per_ml": bact_per_ml,
                "test_od": test_od,
                "wanted_od": wanted_od,
                "is_calibrated": is_calibrated,
            }
        )
    return strains


def calculate_protocol(strain: dict, current_od: float) -> dict:
    """Replicate the exact 'insert od' Excel formulas for a measured Current OD."""
    if not strain["is_calibrated"]:
        raise ValueError(
            f"Strain '{strain['name']}' is missing calibration data (Del / CFU / Test OD) in '{CALIBRATION_SHEET}'."
        )
    if current_od <= 0:
        raise ValueError("Current OD must be greater than zero.")

    wanted_od = float(strain["wanted_od"])
    target_bact_vol = (wanted_od / current_od) * 1000.0
    target_pbs_vol = 1000.0 - target_bact_vol

    # Tube 1 logic (Col J & K)
    if round(target_bact_vol, 1) >= 20:
        t1_bact = "Take directly"
        t1_pbs = ""
    elif round(target_bact_vol * 10, 1) >= 20:
        t1_bact = round(target_bact_vol * 10, 2)
        t1_pbs = round(1000.0 - t1_bact, 2)
    else:
        t1_bact = 100.0
        t1_pbs = 900.0

    # Tube 2 logic (Col L & M)
    if round(target_bact_vol * 10, 1) >= 20:
        t2_from_t1 = "-"
        t2_pbs = ""
    elif round(target_bact_vol * 100, 1) >= 20:
        t2_from_t1 = round(target_bact_vol * 100, 2)
        t2_pbs = round(1000.0 - t2_from_t1, 2)
    else:
        t2_from_t1 = 100.0
        t2_pbs = 900.0

    # Tube 3 logic (Col N & O)
    if round(target_bact_vol * 100, 1) >= 20:
        t3_from_t2 = "-"
        t3_pbs = ""
    elif round(target_bact_vol * 1000, 1) >= 20:
        t3_from_t2 = round(target_bact_vol * 1000, 2)
        t3_pbs = round(1000.0 - t3_from_t2, 2)
    else:
        t3_from_t2 = 100.0
        t3_pbs = 900.0

    # Tube 4 logic (Col P & Q)
    if round(target_bact_vol * 1000, 1) >= 20:
        t4_from_t3 = "-"
        t4_pbs = ""
    elif round(target_bact_vol * 10000, 1) >= 20:
        t4_from_t3 = round(target_bact_vol * 10000, 2)
        t4_pbs = round(1000.0 - t4_from_t3, 2)
    else:
        t4_from_t3 = round(target_bact_vol * 100000, 2)
        t4_pbs = round(1000.0 - t4_from_t3, 2)

    # Build human-readable step-by-step pipetting instructions
    steps = []
    if t1_bact == "Take directly":
        steps.append(
            f"Final Tube (1 mL total): Take {target_bact_vol:.1f} µL bacteria stock + {target_pbs_vol:.1f} µL PBS."
        )
    else:
        steps.append(f"Tube 1 (10⁻¹): Take {t1_bact} µL bacteria stock + {t1_pbs} µL PBS.")
        if t2_from_t1 != "-":
            steps.append(f"Tube 2 (10⁻²): Take {t2_from_t1} µL from Tube 1 + {t2_pbs} µL PBS.")
        if t3_from_t2 != "-":
            steps.append(f"Tube 3 (10⁻³): Take {t3_from_t2} µL from Tube 2 + {t3_pbs} µL PBS.")
        if t4_from_t3 != "-":
            steps.append(f"Tube 4 (10⁻⁴): Take {t4_from_t3} µL from Tube 3 + {t4_pbs} µL PBS.")

    return {
        "bacteria": strain["name"],
        "del_exp": strain["del_exp"],
        "cfu_100ul": strain["cfu_100ul"],
        "bact_per_ml": strain["bact_per_ml"],
        "test_od": strain["test_od"],
        "wanted_od": wanted_od,
        "current_od": current_od,
        "target_bact_vol": round(target_bact_vol, 2),
        "target_pbs_vol": round(target_pbs_vol, 2),
        "t1_bact": t1_bact,
        "t1_pbs": t1_pbs,
        "t2_from_t1": t2_from_t1,
        "t2_pbs": t2_pbs,
        "t3_from_t2": t3_from_t2,
        "t3_pbs": t3_pbs,
        "t4_from_t3": t4_from_t3,
        "t4_pbs": t4_pbs,
        "steps": steps,
        "date": date.today().isoformat(),
    }


def append_result_to_workbook(
    calc: dict,
    excel_path: str = EXCEL_FILENAME,
    wanted_cfu: int = 100,
) -> bytes:
    """Append a new calculation row with today's date to 'expirement results' and return workbook bytes."""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[RESULTS_SHEET]

    # Ensure column T (20) has a 'Date' header
    if not ws.cell(1, 20).value:
        ws.cell(1, 20).value = "Date"

    next_row = ws.max_row + 1
    r = next_row

    # Populate columns A-T matching the exact sheet structure & Excel formulas
    ws.cell(r, 1).value = calc["bacteria"]
    ws.cell(r, 2).value = calc["del_exp"]
    ws.cell(r, 3).value = calc["cfu_100ul"]
    ws.cell(r, 4).value = f'=IFERROR(IF(C{r}="","",C{r}*10^(B{r}+1)),"")'
    ws.cell(r, 5).value = calc["test_od"]
    ws.cell(r, 6).value = f'=IFERROR(IF(OR(D{r}="",E{r}="",D{r}=0),"",(10^6/D{r})*E{r}),"")'
    ws.cell(r, 7).value = calc["current_od"]
    ws.cell(r, 8).value = f'=IFERROR(IF(OR(F{r}="",G{r}="",G{r}=0),"",(F{r}/G{r})*1000),"")'
    ws.cell(r, 9).value = f'=IFERROR(IF(H{r}="","",1000-H{r}),"")'
    ws.cell(r, 10).value = f'=IF(H{r}="","",IF(ROUND(H{r},1)>=20,"Take directly",IF(ROUND(H{r}*10,1)>=20,H{r}*10,100)))'
    ws.cell(r, 11).value = f'=IF(ISNUMBER(J{r}),1000-J{r},"")'
    ws.cell(r, 12).value = f'=IF(H{r}="","",IF(ROUND(H{r}*10,1)>=20,"-",IF(ROUND(H{r}*100,1)>=20,H{r}*100,100)))'
    ws.cell(r, 13).value = f'=IF(ISNUMBER(L{r}),1000-L{r},"")'
    ws.cell(r, 14).value = f'=IF(H{r}="","",IF(ROUND(H{r}*100,1)>=20,"-",IF(ROUND(H{r}*1000,1)>=20,H{r}*1000,100)))'
    ws.cell(r, 15).value = f'=IF(ISNUMBER(N{r}),1000-N{r},"")'
    ws.cell(r, 16).value = f'=IF(H{r}="","",IF(ROUND(H{r}*1000,1)>=20,"-",IF(ROUND(H{r}*10000,1)>=20,H{r}*10000,H{r}*100000)))'
    ws.cell(r, 17).value = f'=IF(ISNUMBER(P{r}),1000-P{r},"")'
    ws.cell(r, 18).value = wanted_cfu
    ws.cell(r, 19).value = None  # Tested CFU after calibration (filled later)
    ws.cell(r, 20).value = calc["date"]

    # Save locally as well so consecutive saves within the same session accumulate
    wb.save(excel_path)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
