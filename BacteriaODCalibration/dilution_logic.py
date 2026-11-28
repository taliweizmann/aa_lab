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
    """Compute minimal-tube 1:10 serial dilutions to inoculate 10^6 bacteria into a 100 mL Erlenmeyer."""
    if not strain["is_calibrated"]:
        raise ValueError(
            f"Strain '{strain['name']}' is missing calibration data (Del / CFU / Test OD) in '{CALIBRATION_SHEET}'."
        )
    if current_od <= 0:
        raise ValueError("Current OD must be greater than zero.")

    wanted_od = float(strain["wanted_od"])
    target_bact_vol = (wanted_od / current_od) * 1000.0  # uL of stock containing 10^6 bacteria

    # Determine minimal number of 1:10 intermediate tubes so final pipetted volume >= 20 uL
    steps = []
    t1_bact, t1_pbs = "Take from Stock", ""
    t2_from_t1, t2_pbs = "-", ""
    t3_from_t2, t3_pbs = "-", ""
    t4_from_t3, t4_pbs = "-", ""

    if round(target_bact_vol, 1) >= 20:
        inoculum_vol = round(target_bact_vol, 1)
        source_label = "Bacteria Stock"
        steps.append(
            f"No dilution tubes needed: Take {inoculum_vol} µL directly from Bacteria Stock into the 100 mL Erlenmeyer."
        )
    elif round(target_bact_vol * 10, 1) >= 20:
        t1_bact, t1_pbs = 100, 900
        inoculum_vol = round(target_bact_vol * 10, 1)
        source_label = "Tube 1 (10⁻¹)"
        steps.append("Tube 1 (10⁻¹): Mix 100 µL Bacteria Stock + 900 µL PBS.")
        steps.append(
            f"Inoculate Erlenmeyer: Take {inoculum_vol} µL from Tube 1 into the 100 mL Erlenmeyer."
        )
    elif round(target_bact_vol * 100, 1) >= 20:
        t1_bact, t1_pbs = 100, 900
        t2_from_t1, t2_pbs = 100, 900
        inoculum_vol = round(target_bact_vol * 100, 1)
        source_label = "Tube 2 (10⁻²)"
        steps.append("Tube 1 (10⁻¹): Mix 100 µL Bacteria Stock + 900 µL PBS.")
        steps.append("Tube 2 (10⁻²): Mix 100 µL from Tube 1 + 900 µL PBS.")
        steps.append(
            f"Inoculate Erlenmeyer: Take {inoculum_vol} µL from Tube 2 into the 100 mL Erlenmeyer."
        )
    elif round(target_bact_vol * 1000, 1) >= 20:
        t1_bact, t1_pbs = 100, 900
        t2_from_t1, t2_pbs = 100, 900
        t3_from_t2, t3_pbs = 100, 900
        inoculum_vol = round(target_bact_vol * 1000, 1)
        source_label = "Tube 3 (10⁻³)"
        steps.append("Tube 1 (10⁻¹): Mix 100 µL Bacteria Stock + 900 µL PBS.")
        steps.append("Tube 2 (10⁻²): Mix 100 µL from Tube 1 + 900 µL PBS.")
        steps.append("Tube 3 (10⁻³): Mix 100 µL from Tube 2 + 900 µL PBS.")
        steps.append(
            f"Inoculate Erlenmeyer: Take {inoculum_vol} µL from Tube 3 into the 100 mL Erlenmeyer."
        )
    else:
        t1_bact, t1_pbs = 100, 900
        t2_from_t1, t2_pbs = 100, 900
        t3_from_t2, t3_pbs = 100, 900
        t4_from_t3, t4_pbs = 100, 900
        inoculum_vol = round(target_bact_vol * 10000, 1)
        source_label = "Tube 4 (10⁻⁴)"
        steps.append("Tube 1 (10⁻¹): Mix 100 µL Bacteria Stock + 900 µL PBS.")
        steps.append("Tube 2 (10⁻²): Mix 100 µL from Tube 1 + 900 µL PBS.")
        steps.append("Tube 3 (10⁻³): Mix 100 µL from Tube 2 + 900 µL PBS.")
        steps.append("Tube 4 (10⁻⁴): Mix 100 µL from Tube 3 + 900 µL PBS.")
        steps.append(
            f"Inoculate Erlenmeyer: Take {inoculum_vol} µL from Tube 4 into the 100 mL Erlenmeyer."
        )

    return {
        "bacteria": strain["name"],
        "del_exp": strain["del_exp"],
        "cfu_100ul": strain["cfu_100ul"],
        "bact_per_ml": strain["bact_per_ml"],
        "test_od": strain["test_od"],
        "wanted_od": wanted_od,
        "current_od": current_od,
        "target_bact_vol": round(target_bact_vol, 2),
        "inoculum_vol": inoculum_vol,
        "source_label": source_label,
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

    # Update header I1 to reflect direct Erlenmeyer inoculum volume and ensure column T (20) is 'Date'
    ws.cell(1, 9).value = "Inoculum Vol (µL)"
    if not ws.cell(1, 20).value:
        ws.cell(1, 20).value = "Date"

    r = ws.max_row + 1

    ws.cell(r, 1).value = calc["bacteria"]
    ws.cell(r, 2).value = calc["del_exp"]
    ws.cell(r, 3).value = calc["cfu_100ul"]
    ws.cell(r, 4).value = f'=IFERROR(IF(C{r}="","",C{r}*10^(B{r}+1)),"")'
    ws.cell(r, 5).value = calc["test_od"]
    ws.cell(r, 6).value = f'=IFERROR(IF(OR(D{r}="",E{r}="",D{r}=0),"",(10^6/D{r})*E{r}),"")'
    ws.cell(r, 7).value = calc["current_od"]
    ws.cell(r, 8).value = f'=IFERROR(IF(OR(F{r}="",G{r}="",G{r}=0),"",(F{r}/G{r})*1000),"")'
    ws.cell(r, 9).value = (
        f'=IFERROR(IF(H{r}="","",IF(ROUND(H{r},1)>=20,H{r},'
        f'IF(ROUND(H{r}*10,1)>=20,H{r}*10,IF(ROUND(H{r}*100,1)>=20,H{r}*100,'
        f'IF(ROUND(H{r}*1000,1)>=20,H{r}*1000,H{r}*10000))))),"")'
    )
    ws.cell(r, 10).value = f'=IF(H{r}="","",IF(ROUND(H{r},1)>=20,"Take from Stock",100))'
    ws.cell(r, 11).value = f'=IF(ISNUMBER(J{r}),900,"")'
    ws.cell(r, 12).value = f'=IF(H{r}="","",IF(ROUND(H{r}*10,1)>=20,"-",100))'
    ws.cell(r, 13).value = f'=IF(ISNUMBER(L{r}),900,"")'
    ws.cell(r, 14).value = f'=IF(H{r}="","",IF(ROUND(H{r}*100,1)>=20,"-",100))'
    ws.cell(r, 15).value = f'=IF(ISNUMBER(N{r}),900,"")'
    ws.cell(r, 16).value = f'=IF(H{r}="","",IF(ROUND(H{r}*1000,1)>=20,"-",100))'
    ws.cell(r, 17).value = f'=IF(ISNUMBER(P{r}),900,"")'
    ws.cell(r, 18).value = wanted_cfu
    ws.cell(r, 19).value = None
    ws.cell(r, 20).value = calc["date"]

    wb.save(excel_path)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()
