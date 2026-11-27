from copy import deepcopy
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo
from xml.etree import ElementTree as ET


ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "inputs/CRE_Acquisition_Model.xlsx"
OUTPUT_DIR = ROOT / "outputs/jv_waterfall_model"
OUTPUT = OUTPUT_DIR / "CRE_Acquisition_JV_Waterfall_Model.xlsx"

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CONTENT = "http://schemas.openxmlformats.org/package/2006/content-types"

ET.register_namespace("", MAIN)
ET.register_namespace("r", REL_DOC)


def inline_cell(ref: str, style: int, text: str) -> ET.Element:
    cell = ET.Element(f"{{{MAIN}}}c", {"r": ref, "s": str(style), "t": "inlineStr"})
    inline = ET.SubElement(cell, f"{{{MAIN}}}is")
    node = ET.SubElement(inline, f"{{{MAIN}}}t")
    node.text = text
    return cell


def numeric_cell(ref: str, style: int, value: float, formula: str | None = None) -> ET.Element:
    cell = ET.Element(f"{{{MAIN}}}c", {"r": ref, "s": str(style), "t": "n"})
    if formula is not None:
        formula_node = ET.SubElement(cell, f"{{{MAIN}}}f")
        formula_node.text = formula
    value_node = ET.SubElement(cell, f"{{{MAIN}}}v")
    value_node.text = f"{value:.15g}"
    return cell


def formula_string_cell(ref: str, style: int, formula: str, value: str) -> ET.Element:
    cell = ET.Element(f"{{{MAIN}}}c", {"r": ref, "s": str(style), "t": "str"})
    formula_node = ET.SubElement(cell, f"{{{MAIN}}}f")
    formula_node.text = formula
    value_node = ET.SubElement(cell, f"{{{MAIN}}}v")
    value_node.text = value
    return cell


def column_name(number: int) -> str:
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def source_returns(files: dict[str, bytes]) -> tuple[list[str], list[float], list[float]]:
    returns = ET.fromstring(files["xl/worksheets/sheet7.xml"])
    values: dict[str, float] = {}
    for cell in returns.findall(f".//{{{MAIN}}}c"):
        value = cell.find(f"{{{MAIN}}}v")
        if value is not None and value.text is not None:
            try:
                values[cell.attrib["r"]] = float(value.text)
            except ValueError:
                pass
    source_columns = [column_name(number) for number in range(5, 66)]
    dates = [values[f"{column}40"] for column in source_columns]
    cash_flows = [values[f"{column}46"] for column in source_columns]
    return source_columns, dates, cash_flows


def add_jv_summary(files: dict[str, bytes], waterfall_sheet: bytes) -> None:
    waterfall = ET.fromstring(waterfall_sheet)
    waterfall_values: dict[str, float] = {}
    for cell in waterfall.findall(f".//{{{MAIN}}}c"):
        value = cell.find(f"{{{MAIN}}}v")
        if value is not None and value.text is not None:
            try:
                waterfall_values[cell.attrib["r"]] = float(value.text)
            except ValueError:
                pass

    summary = ET.fromstring(files["xl/worksheets/sheet1.xml"])
    sheet_data = summary.find(f"{{{MAIN}}}sheetData")
    if sheet_data is None:
        raise RuntimeError("Summary sheet data is missing")
    rows = {row.attrib["r"]: row for row in sheet_data}

    def replace_cell(row_number: int, ref: str, cell: ET.Element) -> None:
        row = rows[str(row_number)]
        for existing in list(row):
            if existing.tag == f"{{{MAIN}}}c" and existing.attrib.get("r") == ref:
                row.remove(existing)
        row.append(cell)

    def add_text(row_number: int, ref: str, style: int, value: str) -> None:
        replace_cell(row_number, ref, inline_cell(ref, style, value))

    def add_link(row_number: int, ref: str, style: int, source_ref: str) -> None:
        replace_cell(
            row_number,
            ref,
            numeric_cell(ref, style, waterfall_values[source_ref], f"'JV Waterfall'!{source_ref}"),
        )

    add_text(29, "J29", 9, "JV waterfall returns")
    for ref, value in (("J30", "Metric"), ("M30", "Total JV"), ("P30", "LP"), ("S30", "GP")):
        add_text(30, ref, 31, value)

    metrics = [
        (31, "Total contributions", 33, "D131", "F131", "G131"),
        (32, "Total distributions", 33, "D132", "F159", "G159"),
        (33, "Net profit", 33, "D133", "F160", "G160"),
        (34, "XIRR", 17, "D134", "F161", "G161"),
        (35, "Equity multiple", 19, "D135", "F162", "G162"),
        (36, "Share of total JV profit", 17, "D136", "F163", "G163"),
    ]
    for row_number, label, style, total_ref, lp_ref, gp_ref in metrics:
        add_text(row_number, f"J{row_number}", 14, label)
        add_link(row_number, f"M{row_number}", style, total_ref)
        add_link(row_number, f"P{row_number}", style, lp_ref)
        add_link(row_number, f"S{row_number}", style, gp_ref)

    add_text(38, "J38", 14, "GP promote above ownership share")
    add_link(38, "M38", 33, "G141")
    add_text(38, "P38", 14, "GP total profit distributions")
    add_link(38, "S38", 33, "G140")
    add_text(39, "J39", 14, "GP clawback payable at liquidation")
    add_link(39, "M39", 33, "G149")

    files["xl/worksheets/sheet1.xml"] = ET.tostring(summary, encoding="utf-8", xml_declaration=True)


def add_jv_sensitivities(files: dict[str, bytes], dates: list[float], source_cash_flows: list[float]) -> None:
    sensitivity = ET.fromstring(files["xl/worksheets/sheet8.xml"])
    dimension = sensitivity.find(f"{{{MAIN}}}dimension")
    if dimension is not None:
        dimension.attrib["ref"] = "A1:U60"
    sheet_data = sensitivity.find(f"{{{MAIN}}}sheetData")
    if sheet_data is None:
        raise RuntimeError("Sensitivity sheet data is missing")

    existing_rows = {int(row.attrib["r"]): row for row in sheet_data}
    for row_number in range(44, 61):
        if row_number not in existing_rows:
            row = ET.Element(f"{{{MAIN}}}row", {"r": str(row_number)})
            sheet_data.append(row)
            existing_rows[row_number] = row

    def add_text(row_number: int, ref: str, style: int, value: str) -> None:
        existing_rows[row_number].append(inline_cell(ref, style, value))

    def add_number(row_number: int, ref: str, style: int, value: float) -> None:
        existing_rows[row_number].append(numeric_cell(ref, style, value))

    def xirr(series: list[float], series_dates: list[float]) -> float:
        base = series_dates[0]

        def xnpv(rate: float) -> float:
            return sum(value / ((1 + rate) ** ((date - base) / 365)) for value, date in zip(series, series_dates))

        lower, upper = -0.999, 10.0
        for _ in range(250):
            midpoint = (lower + upper) / 2
            if xnpv(midpoint) > 0:
                lower = midpoint
            else:
                upper = midpoint
        return (lower + upper) / 2

    def run_waterfall(
        cash_flows: list[float],
        case_dates: list[float],
        annual_preference: float = 0.08,
        tier5_gp_share: float = 0.30,
    ) -> dict[str, float]:
        monthly_rate = (1 + annual_preference) ** (1 / 12) - 1
        lp_balance = 0.0
        gp_balance = 0.0
        unpaid_preference = 0.0
        cumulative_lp_profit = 0.0
        cumulative_gp_profit = 0.0
        lp_cash_flows: list[float] = []
        gp_cash_flows: list[float] = []
        gp_target_share = 0.20
        hurdle = 0.12
        tier4_lp_share = 0.80
        tier4_gp_share = 0.20
        tier5_lp_share = 1 - tier5_gp_share
        gp_profit_distributions = 0.0
        base = case_dates[0]

        for offset, selected_cash_flow in enumerate(cash_flows):
            capital_call = max(-selected_cash_flow, 0)
            cash_available = max(selected_cash_flow, 0)
            lp_contribution = capital_call * 0.90
            gp_contribution = capital_call * 0.10
            opening_lp_capital = lp_balance
            accrued_preference = (opening_lp_capital + unpaid_preference) * (0 if offset == 0 else monthly_rate)
            lp_capital_before_return = opening_lp_capital + lp_contribution
            gp_capital_before_return = gp_balance + gp_contribution
            total_capital_before_return = lp_capital_before_return + gp_capital_before_return
            total_capital_return = min(cash_available, total_capital_before_return)
            lp_capital_return = 0 if total_capital_before_return == 0 else total_capital_return * lp_capital_before_return / total_capital_before_return
            gp_capital_return = total_capital_return - lp_capital_return
            cash_after_capital = cash_available - total_capital_return
            preference_due = unpaid_preference + accrued_preference
            preference_paid = min(cash_after_capital, preference_due)
            cash_after_preference = cash_after_capital - preference_paid
            ending_preference = max(preference_due - preference_paid, 0)
            cumulative_lp_profit += preference_paid
            catchup_required = max(cumulative_lp_profit * gp_target_share / (1 - gp_target_share) - cumulative_gp_profit, 0)
            catchup_paid = min(cash_after_preference, catchup_required)
            cash_after_catchup = cash_after_preference - catchup_paid
            cumulative_gp_profit += catchup_paid

            lp_before_promote = -lp_contribution + lp_capital_return + preference_paid
            if offset == 0:
                lp_cash_required = max(-lp_before_promote, 0)
            else:
                prior_pv = sum(
                    value / ((1 + hurdle) ** ((case_dates[index] - base) / 365))
                    for index, value in enumerate(lp_cash_flows)
                )
                lp_cash_required = max(-prior_pv * ((1 + hurdle) ** ((case_dates[offset] - base) / 365)) - lp_before_promote, 0)
            tier4_total = min(cash_after_catchup, lp_cash_required / tier4_lp_share)
            lp_tier4 = tier4_total * tier4_lp_share
            gp_tier4 = tier4_total * tier4_gp_share
            tier5_total = cash_after_catchup - tier4_total
            lp_tier5 = tier5_total * tier5_lp_share
            gp_tier5 = tier5_total * tier5_gp_share
            lp_period_cash_flow = lp_before_promote + lp_tier4 + lp_tier5
            gp_period_cash_flow = -gp_contribution + gp_capital_return + catchup_paid + gp_tier4 + gp_tier5
            lp_cash_flows.append(lp_period_cash_flow)
            gp_cash_flows.append(gp_period_cash_flow)
            cumulative_lp_profit += lp_tier4 + lp_tier5
            cumulative_gp_profit += gp_tier4 + gp_tier5
            gp_profit_distributions += catchup_paid + gp_tier4 + gp_tier5
            lp_balance = max(lp_capital_before_return - lp_capital_return, 0)
            gp_balance = max(gp_capital_before_return - gp_capital_return, 0)
            unpaid_preference = ending_preference

        total_contributions = -sum(value for value in cash_flows if value < 0)
        total_distributions = sum(value for value in cash_flows if value > 0)
        total_profit = total_distributions - total_contributions
        gp_contributions = -sum(value for value in gp_cash_flows if value < 0)
        gp_distributions = sum(value for value in gp_cash_flows if value > 0)
        gp_profit = gp_distributions - gp_contributions
        return {
            "lp_xirr": xirr(lp_cash_flows, case_dates),
            "gp_xirr": xirr(gp_cash_flows, case_dates),
            "gp_promote": max(gp_profit - total_profit * 0.10, 0),
            "gp_profit_distributions": gp_profit_distributions,
        }

    final_distributions = [45000.0, 55184.5897861639, 65000.0]
    hold_months = [36, 48, 60]

    add_text(45, "C45", 9, "LP XIRR: final distribution versus holding period")
    add_text(45, "K45", 9, "GP XIRR: final distribution versus holding period")
    for anchor in ("C", "K"):
        add_text(46, f"{anchor}46", 31, "Exit value / hold")
    for ref, label in (("D46", "3 years"), ("E46", "4 years"), ("F46", "5 years"), ("L46", "3 years"), ("M46", "4 years"), ("N46", "5 years")):
        add_text(46, ref, 31, label)

    for row_offset, final_distribution in enumerate(final_distributions, start=47):
        add_number(row_offset, f"C{row_offset}", 33, final_distribution)
        add_number(row_offset, f"K{row_offset}", 33, final_distribution)
        for column_offset, months in enumerate(hold_months):
            case_cash_flows = [source_cash_flows[0]]
            for month in range(1, months):
                value = source_cash_flows[month]
                case_cash_flows.append(value * 1.25 if value > 0 else value)
            case_cash_flows.append(final_distribution)
            case_dates = dates[: months + 1]
            results = run_waterfall(case_cash_flows, case_dates)
            add_number(row_offset, f"{column_name(4 + column_offset)}{row_offset}", 35, results["lp_xirr"])
            add_number(row_offset, f"{column_name(12 + column_offset)}{row_offset}", 35, results["gp_xirr"])

    add_text(52, "C52", 145, "Captured JV sensitivity. Holding-period cases truncate the monthly cash-flow schedule and apply the selected final distribution in the exit month.")

    add_text(54, "C54", 9, "LP XIRR: preferred return versus final distribution")
    add_text(54, "K54", 9, "GP promote: Tier 5 GP share versus final distribution")
    add_text(55, "C55", 31, "Pref rate / exit value")
    add_text(55, "K55", 31, "Tier 5 share / exit")
    for column_offset, final_distribution in enumerate(final_distributions):
        add_number(55, f"{column_name(4 + column_offset)}55", 33, final_distribution)
        add_number(55, f"{column_name(12 + column_offset)}55", 33, final_distribution)

    base_cash_flows = [source_cash_flows[0]]
    for month in range(1, 60):
        value = source_cash_flows[month]
        base_cash_flows.append(value * 1.25 if value > 0 else value)
    base_dates = dates[:61]

    for row_offset, preference in enumerate((0.06, 0.08, 0.10), start=56):
        add_number(row_offset, f"C{row_offset}", 140, preference)
        for column_offset, final_distribution in enumerate(final_distributions):
            case_cash_flows = base_cash_flows + [final_distribution]
            results = run_waterfall(case_cash_flows, base_dates, annual_preference=preference)
            add_number(row_offset, f"{column_name(4 + column_offset)}{row_offset}", 35, results["lp_xirr"])

    for row_offset, promote_share in enumerate((0.25, 0.30, 0.35), start=56):
        add_number(row_offset, f"K{row_offset}", 140, promote_share)
        for column_offset, final_distribution in enumerate(final_distributions):
            case_cash_flows = base_cash_flows + [final_distribution]
            results = run_waterfall(case_cash_flows, base_dates, tier5_gp_share=promote_share)
            add_number(row_offset, f"{column_name(12 + column_offset)}{row_offset}", 33, results["gp_promote"])

    add_text(60, "C60", 145, "Captured through independent waterfall recalculation. Refresh these tables after changing core JV assumptions or the illustrative cash-flow case.")
    files["xl/worksheets/sheet8.xml"] = ET.tostring(sensitivity, encoding="utf-8", xml_declaration=True)


def add_jv_investment_memo(files: dict[str, bytes], waterfall_sheet: bytes) -> None:
    waterfall = ET.fromstring(waterfall_sheet)
    waterfall_values = {
        cell.attrib["r"]: float(value.text)
        for cell in waterfall.findall(f".//{{{MAIN}}}c")
        if (value := cell.find(f"{{{MAIN}}}v")) is not None and value.text is not None
    }
    memo = ET.fromstring(files["xl/worksheets/sheet2.xml"])
    dimension = memo.find(f"{{{MAIN}}}dimension")
    if dimension is not None:
        dimension.attrib["ref"] = "C2:I55"
    sheet_data = memo.find(f"{{{MAIN}}}sheetData")
    if sheet_data is None:
        raise RuntimeError("Investment Memo sheet data is missing")
    rows = {int(row.attrib["r"]): row for row in sheet_data}
    for row_number in range(42, 56):
        if row_number not in rows:
            rows[row_number] = ET.Element(f"{{{MAIN}}}row", {"r": str(row_number)})
            sheet_data.append(rows[row_number])

    rows[42].append(inline_cell("C42", 46, "Illustrative JV structure"))
    rows[43].append(inline_cell("C43", 56, "Metric"))
    rows[43].append(inline_cell("F43", 56, "Result"))
    metrics = [
        (44, "Total JV XIRR", 51, "D134"),
        (45, "LP XIRR after clawback", 51, "F161"),
        (46, "GP XIRR after clawback", 51, "G161"),
        (47, "LP equity multiple", 54, "F162"),
        (48, "GP equity multiple", 54, "G162"),
        (49, "GP promote above ownership share", 50, "G141"),
        (50, "GP clawback payable", 50, "G149"),
    ]
    for row_number, label, style, source_ref in metrics:
        rows[row_number].append(inline_cell(f"C{row_number}", 57, label))
        rows[row_number].append(numeric_cell(f"F{row_number}", style, waterfall_values[source_ref], f"'JV Waterfall'!{source_ref}"))

    total_jv_xirr = waterfall_values["D134"]
    lp_xirr = waterfall_values["F161"]
    gp_xirr = waterfall_values["G161"]
    promote = waterfall_values["G141"]
    clawback = waterfall_values["G149"]
    rows[52].append(inline_cell("C52", 46, "JV interpretation"))
    rows[53].append(inline_cell("C53", 55, "Partner returns"))
    rows[53].append(
        formula_string_cell(
            "D53",
            29,
            '"The illustrative JV case produces a "&TEXT(\'JV Waterfall\'!D134,"0.00%")&" total JV XIRR, a "&TEXT(\'JV Waterfall\'!F161,"0.00%")&" LP XIRR and a "&TEXT(\'JV Waterfall\'!G161,"0.00%")&" GP XIRR."',
            f"The illustrative JV case produces a {total_jv_xirr:.2%} total JV XIRR, a {lp_xirr:.2%} LP XIRR and a {gp_xirr:.2%} GP XIRR.",
        )
    )
    rows[54].append(inline_cell("C54", 55, "Promote outcome"))
    rows[54].append(
        formula_string_cell(
            "D54",
            29,
            '"The GP receives £"&TEXT(\'JV Waterfall\'!G141,"#,##0.00")&" of promote above its ownership share; final clawback payable is £"&TEXT(\'JV Waterfall\'!G149,"#,##0.00")&"."',
            f"The GP receives £{promote:,.2f} of promote above its ownership share; final clawback payable is £{clawback:,.2f}.",
        )
    )
    rows[55].append(inline_cell("C55", 55, "Case distinction"))
    rows[55].append(inline_cell("D55", 29, "These partner returns use the labelled illustrative JV cash-flow case and do not replace the acquisition Base-case recommendation above."))
    sheet_data[:] = sorted(list(sheet_data), key=lambda row: int(row.attrib["r"]))
    files["xl/worksheets/sheet2.xml"] = ET.tostring(memo, encoding="utf-8", xml_declaration=True)

    workbook = ET.fromstring(files["xl/workbook.xml"])
    defined_names = workbook.find(f"{{{MAIN}}}definedNames")
    if defined_names is not None:
        for defined_name in defined_names:
            if defined_name.attrib.get("name") == "_xlnm.Print_Area" and (defined_name.text or "").startswith("'Investment Memo'!"):
                defined_name.text = "'Investment Memo'!$C$1:$I$55"
    files["xl/workbook.xml"] = ET.tostring(workbook, encoding="utf-8", xml_declaration=True)


def add_jv_checks(files: dict[str, bytes]) -> None:
    checks = ET.fromstring(files["xl/worksheets/sheet9.xml"])
    dimension = checks.find(f"{{{MAIN}}}dimension")
    if dimension is not None:
        dimension.attrib["ref"] = "A1:U136"
    sheet_data = checks.find(f"{{{MAIN}}}sheetData")
    if sheet_data is None:
        raise RuntimeError("Checks sheet data is missing")

    rows = {int(row.attrib["r"]): row for row in sheet_data}
    for row_number in list(range(106, 124)) + list(range(126, 137)):
        if row_number not in rows:
            row = ET.Element(f"{{{MAIN}}}row", {"r": str(row_number)})
            sheet_data.append(row)
            rows[row_number] = row

    rows[106].append(inline_cell("C106", 9, "JV waterfall checks"))
    for ref, label in (("C107", "Check"), ("D107", "Result"), ("E107", "Tolerance"), ("F107", "Status")):
        rows[107].append(inline_cell(ref, 10, label))

    check_specs = [
        (108, "Ownership shares", "'JV Waterfall'!D41+'JV Waterfall'!D42-1", 0.0, "ABS(D108-E108)<0.000001"),
        (109, "Contribution funding", "SUMPRODUCT(ABS('JV Waterfall'!F57:BN57))", 0.0, "ABS(D109-E109)<0.01"),
        (110, "Tier 1 allocation", "SUMPRODUCT(ABS('JV Waterfall'!F82:BN82))", 0.0, "ABS(D110-E110)<0.01"),
        (111, "Preferred-return balance", "MIN('JV Waterfall'!F70:BN70)", 0.0, "D111>=E111"),
        (112, "Tier 2 allocation", "SUMPRODUCT(ABS('JV Waterfall'!F92:BN92))", 0.0, "ABS(D112-E112)<0.01"),
        (113, "Tier 3 allocation", "SUMPRODUCT(ABS('JV Waterfall'!F105:BN105))", 0.0, "ABS(D113-E113)<0.01"),
        (114, "Promote allocation", "SUMPRODUCT(ABS('JV Waterfall'!F127:BN127))", 0.0, "ABS(D114-E114)<0.01"),
        (115, "Partner distributions", "'JV Waterfall'!D142", 0.0, "ABS(D115-E115)<0.01"),
        (116, "Clawback cap", "'JV Waterfall'!G150", 0.0, "ABS(D116-E116)<0.01"),
        (117, "Post-clawback profit", "'JV Waterfall'!D164", 0.0, "ABS(D117-E117)<0.01"),
        (118, "Partner contributions", "'JV Waterfall'!F131+'JV Waterfall'!G131-'JV Waterfall'!D131", 0.0, "ABS(D118-E118)<0.01"),
        (119, "Summary partner profit", "Summary!P33+Summary!S33-Summary!M33", 0.0, "ABS(D119-E119)<0.01"),
        (120, "Summary clawback", "Summary!M39-'JV Waterfall'!G149", 0.0, "ABS(D120-E120)<0.01"),
        (121, "Memo JV XIRRs", "'Investment Memo'!F44-'JV Waterfall'!D134+'Investment Memo'!F45-'JV Waterfall'!F161+'Investment Memo'!F46-'JV Waterfall'!G161", 0.0, "ABS(D121-E121)<0.0001"),
        (122, "Memo JV equity multiples", "'Investment Memo'!F47-'JV Waterfall'!F162+'Investment Memo'!F48-'JV Waterfall'!G162", 0.0, "ABS(D122-E122)<0.0001"),
        (123, "Memo promote and clawback", "'Investment Memo'!F49-'JV Waterfall'!G141+'Investment Memo'!F50-'JV Waterfall'!G149", 0.0, "ABS(D123-E123)<0.01"),
    ]
    for row_number, label, formula, cached_value, condition in check_specs:
        rows[row_number].append(inline_cell(f"C{row_number}", 13, label))
        rows[row_number].append(numeric_cell(f"D{row_number}", 153, cached_value, formula))
        rows[row_number].append(numeric_cell(f"E{row_number}", 153, 0.0))
        rows[row_number].append(formula_string_cell(f"F{row_number}", 83, f'IF({condition},"OK","ERROR")', "OK"))

    rows[126].append(inline_cell("C126", 9, "JV boundary tests — captured"))
    for ref, label in (("C127", "Scenario"), ("F127", "Observed result"), ("J127", "Required outcome"), ("M127", "Status")):
        rows[127].append(inline_cell(ref, 10, label))
    boundary_tests = [
        (128, "Proceeds below contributed capital", "£2,000.00 capital remains unreturned", "No preference or promote", "PASS"),
        (129, "Capital returned; preference partial", "£3,223.95 LP preference remains unpaid", "Capital returned before preference", "PASS"),
        (130, "Preference full; catch-up partial", "£876.05 GP catch-up paid", "Catch-up limited to available cash", "PASS"),
        (131, "Distribution at 12% LP hurdle", "LP XIRR equals 12.00%", "No Tier 5 allocation", "PASS"),
        (132, "Distribution crosses LP hurdle", "LP XIRR equals 15.20%", "Tier 4 then Tier 5", "PASS"),
        (133, "Additional capital call", "£1,000.00 funded 90% LP / 10% GP", "Capital balances increase and return", "PASS"),
        (134, "Weak exit after interim promote", "£2,113.80 GP clawback", "Excess promote returned to LP", "PASS"),
    ]
    for row_number, scenario, observed, expected, status in boundary_tests:
        rows[row_number].append(inline_cell(f"C{row_number}", 13, scenario))
        rows[row_number].append(inline_cell(f"F{row_number}", 13, observed))
        rows[row_number].append(inline_cell(f"J{row_number}", 13, expected))
        rows[row_number].append(inline_cell(f"M{row_number}", 13, status))
    rows[136].append(inline_cell("C136", 14, "Captured through independent synthetic cash-flow tests. Rerun the boundary-test pack after changing waterfall logic or tier terms."))

    files["xl/worksheets/sheet9.xml"] = ET.tostring(checks, encoding="utf-8", xml_declaration=True)


def add_jv_guide(files: dict[str, bytes]) -> None:
    guide = ET.fromstring(files["xl/worksheets/sheet10.xml"])
    sheet_data = guide.find(f"{{{MAIN}}}sheetData")
    if sheet_data is None:
        raise RuntimeError("Guide sheet data is missing")
    rows = {int(row.attrib["r"]): row for row in sheet_data}

    def replace(ref: str, cell: ET.Element) -> None:
        row_number = int("".join(character for character in ref if character.isdigit()))
        if row_number not in rows:
            rows[row_number] = ET.Element(f"{{{MAIN}}}row", {"r": str(row_number)})
            sheet_data.append(rows[row_number])
        row = rows[row_number]
        for existing in list(row):
            if existing.tag == f"{{{MAIN}}}c" and existing.attrib.get("r") == ref:
                row.remove(existing)
        row.append(cell)

    replace("D5", inline_cell("D5", 157, "Step 17 — documentation and handoff"))
    replace("E10", inline_cell("E10", 159, "Start with Summary, then trace property returns through Returns and partner allocations through JV Waterfall."))
    replace("E11", inline_cell("E11", 159, "Scenario and sensitivity grids are captured outputs; refresh them after changing core property or JV assumptions."))
    replace("C23", inline_cell("C23", 47, "JV Waterfall"))
    replace("D23", inline_cell("D23", 160, "Partner contributions, capital return, LP preference, GP catch-up, promote tiers, clawback and partner returns"))
    replace("C32", inline_cell("C32", 47, "JV waterfall"))
    replace("D32", inline_cell("D32", 160, "90% LP and 10% GP contributions; 8% LP preference; 20% GP catch-up; 80%/20% split to a 12% LP XIRR; 70%/30% thereafter."))
    replace("C33", inline_cell("C33", 47, "Illustrative JV case"))
    replace("D33", inline_cell("D33", 160, "The property underwriting remains unchanged. A labelled illustrative cash-flow case demonstrates every waterfall tier and partner return."))
    replace("C35", inline_cell("C35", 161, "The model excludes corporate and investor tax, VAT, foreign exchange, ground rent, development, refinancing, multiple debt tranches, Monte Carlo lease outcomes, multiple partner entities, partner defaults and tax distributions."))
    replace("D35", inline_cell("D35", 161, ""))

    sheet_data[:] = sorted(list(sheet_data), key=lambda row: int(row.attrib["r"]))

    files["xl/worksheets/sheet10.xml"] = ET.tostring(guide, encoding="utf-8", xml_declaration=True)


def build_sheet(source_columns: list[str], dates: list[float], cash_flows: list[float]) -> bytes:
    root = ET.Element(f"{{{MAIN}}}worksheet")
    sheet_pr = ET.SubElement(root, f"{{{MAIN}}}sheetPr", {"filterMode": "false"})
    ET.SubElement(sheet_pr, f"{{{MAIN}}}pageSetUpPr", {"fitToPage": "true"})
    ET.SubElement(root, f"{{{MAIN}}}dimension", {"ref": "C2:BN164"})

    views = ET.SubElement(root, f"{{{MAIN}}}sheetViews")
    view = ET.SubElement(
        views,
        f"{{{MAIN}}}sheetView",
        {
            "showFormulas": "false",
            "showGridLines": "false",
            "showRowColHeaders": "true",
            "showZeros": "true",
            "rightToLeft": "false",
            "tabSelected": "false",
            "showOutlineSymbols": "true",
            "defaultGridColor": "true",
            "view": "normal",
            "topLeftCell": "A1",
            "colorId": "64",
            "zoomScale": "100",
            "zoomScaleNormal": "100",
            "zoomScalePageLayoutView": "100",
            "workbookViewId": "0",
        },
    )
    ET.SubElement(view, f"{{{MAIN}}}pane", {"xSplit": "5", "ySplit": "130", "topLeftCell": "F131", "activePane": "bottomRight", "state": "frozen"})
    ET.SubElement(view, f"{{{MAIN}}}selection", {"pane": "topLeft", "activeCell": "A1", "activeCellId": "0", "sqref": "A1"})
    ET.SubElement(view, f"{{{MAIN}}}selection", {"pane": "topRight", "activeCell": "F1", "activeCellId": "0", "sqref": "F1"})
    ET.SubElement(view, f"{{{MAIN}}}selection", {"pane": "bottomLeft", "activeCell": "C36", "activeCellId": "0", "sqref": "C36"})
    ET.SubElement(view, f"{{{MAIN}}}selection", {"pane": "bottomRight", "activeCell": "F36", "activeCellId": "0", "sqref": "F36"})
    ET.SubElement(root, f"{{{MAIN}}}sheetFormatPr", {"baseColWidth": "10", "defaultRowHeight": "15"})

    cols = ET.SubElement(root, f"{{{MAIN}}}cols")
    for attrs in (
        {"min": "1", "max": "2", "width": "3", "style": "1", "customWidth": "true"},
        {"min": "3", "max": "3", "width": "29", "style": "1", "customWidth": "true"},
        {"min": "4", "max": "4", "width": "24", "style": "1", "customWidth": "true"},
        {"min": "5", "max": "5", "width": "3", "style": "1", "customWidth": "true"},
        {"min": "6", "max": "66", "width": "11", "style": "1", "customWidth": "true"},
    ):
        ET.SubElement(cols, f"{{{MAIN}}}col", attrs)

    data = ET.SubElement(root, f"{{{MAIN}}}sheetData")

    rows = {
        2: [("C2", 3, "JV Waterfall")],
        4: [("C4", 5, "Partner contributions, distribution tiers and returns")],
        5: [("C5", 6, "Model stage"), ("D5", 7, "Step 19 — boundary-test pack")],
        7: [("C7", 9, "Workbook integration")],
        8: [("C8", 31, "Workbook role"), ("D8", 31, "Owning worksheet"), ("F8", 31, "Purpose")],
        9: [("C9", 32, "Headline partner returns"), ("D9", 32, "Summary"), ("F9", 14, "LP, GP and total JV return metrics")],
        10: [("C10", 32, "JV terms and controls"), ("D10", 32, "Assumptions"), ("F10", 14, "Authoritative ownership, preference, catch-up and promote inputs")],
        11: [("C11", 32, "Cash available to equity"), ("D11", 32, "Returns"), ("F11", 14, "Dated levered equity cash flow feeding the waterfall")],
        12: [("C12", 32, "Partner allocation build"), ("D12", 32, "JV Waterfall"), ("F12", 14, "Capital accounts, preference accrual and tier allocations")],
        13: [("C13", 32, "JV performance sensitivities"), ("D13", 32, "Sensitivity"), ("F13", 14, "LP IRR, GP IRR and promote results under selected cases")],
        14: [("C14", 32, "Independent reconciliations"), ("D14", 32, "Checks"), ("F14", 14, "Contribution, distribution and waterfall integrity tests")],
        16: [("C16", 9, "Planned waterfall sections")],
        17: [("C17", 31, "Section"), ("D17", 31, "Planned content"), ("F17", 31, "Status after Step 4")],
        18: [("C18", 32, "JV assumptions"), ("D18", 14, "Ownership and promote terms"), ("F18", 14, "Architecture established")],
        19: [("C19", 32, "Source cash flow"), ("D19", 14, "Original and illustrative cases"), ("F19", 14, "Schedule established")],
        20: [("C20", 32, "Partner capital accounts"), ("D20", 14, "Capital account roll-forward"), ("F20", 14, "Capital return established")],
        21: [("C21", 32, "Preferred return"), ("D21", 14, "Accrual and payment schedule"), ("F21", 14, "Schedule established")],
        22: [("C22", 32, "Catch-up and promote"), ("D22", 14, "Tiered distribution schedule"), ("F22", 14, "Promote tiers established")],
        23: [("C23", 32, "Partner cash flows"), ("D23", 14, "Partner returns by date"), ("F23", 14, "Returns calculated")],
        24: [("C24", 32, "Clawback"), ("D24", 14, "Final over-distribution test"), ("F24", 14, "Completed")],
        26: [("C26", 9, "Architecture note")],
        27: [("C27", 14, "The waterfall remains downstream of property operations, debt and exit valuation. Total partner distributions must always reconcile to cash available to the JV.")],
        29: [("C29", 9, "Illustrative performance case")],
        30: [("C30", 31, "Input"), ("D30", 31, "Value"), ("F30", 31, "Purpose")],
        31: [("C31", 32, "Positive interim cash-flow uplift"), ("F31", 14, "Raises positive operating distributions while preserving capital calls")],
        32: [("C32", 32, "Final distribution"), ("F32", 14, "Calibrated to produce a 16.0% total JV XIRR")],
        34: [("C34", 9, "Dated cash available to the JV")],
        35: [("C35", 31, "Cash-flow line"), ("D35", 31, "Case treatment")],
        36: [("C36", 32, "Cash-flow date"), ("D36", 14, "Linked from Returns")],
        37: [("C37", 32, "Original underwriting case"), ("D37", 14, "Linked from Returns")],
        38: [("C38", 32, "Illustrative performance case"), ("D38", 14, "Transparent calibration")],
        40: [("C40", 9, "Partner capital accounts")],
        41: [("C41", 32, "LP contribution share"), ("F41", 14, "Capital provider")],
        42: [("C42", 32, "GP contribution share"), ("F42", 14, "Operating partner")],
        44: [("C44", 31, "Capital-account line"), ("D44", 31, "Calculation")],
        45: [("C45", 32, "Cash-flow date"), ("D45", 14, "Linked from source schedule")],
        46: [("C46", 32, "Selected JV cash flow"), ("D46", 14, "Illustrative performance case")],
        47: [("C47", 32, "JV capital call"), ("D47", 14, "Absolute value of negative JV cash flow")],
        48: [("C48", 32, "Cash available for distribution"), ("D48", 14, "Positive JV cash flow")],
        49: [("C49", 32, "LP contribution"), ("D49", 14, "Capital call multiplied by LP share")],
        50: [("C50", 32, "GP contribution"), ("D50", 14, "Capital call multiplied by GP share")],
        51: [("C51", 32, "LP opening unreturned capital"), ("D51", 14, "Prior-period closing balance")],
        52: [("C52", 32, "LP capital returned"), ("D52", 14, "Populated with Tier 1 in Step 8")],
        53: [("C53", 37, "LP closing unreturned capital"), ("D53", 14, "Opening capital plus contributions less capital returned")],
        54: [("C54", 32, "GP opening unreturned capital"), ("D54", 14, "Prior-period closing balance")],
        55: [("C55", 32, "GP capital returned"), ("D55", 14, "Populated with Tier 1 in Step 8")],
        56: [("C56", 37, "GP closing unreturned capital"), ("D56", 14, "Opening capital plus contributions less capital returned")],
        57: [("C57", 37, "Contribution funding check"), ("D57", 14, "LP plus GP contributions less JV capital call")],
        59: [("C59", 9, "LP preferred return")],
        60: [("C60", 32, "Annual preferred-return rate"), ("F60", 14, "LP-only compounded preferred return")],
        61: [("C61", 32, "Effective monthly rate"), ("F61", 14, "Equivalent monthly rate derived from the annual preference")],
        62: [("C62", 31, "Preferred-return line"), ("D62", 31, "Calculation")],
        63: [("C63", 32, "Cash-flow date"), ("D63", 14, "Linked from capital-account schedule")],
        64: [("C64", 32, "LP opening unreturned capital"), ("D64", 14, "Capital outstanding at the start of the period")],
        65: [("C65", 32, "LP contribution"), ("D65", 14, "Contribution made on the period-end date")],
        66: [("C66", 32, "Opening unpaid preferred return"), ("D66", 14, "Prior-period ending balance")],
        67: [("C67", 32, "Monthly preferred-return rate"), ("D67", 14, "Zero on acquisition date; effective monthly rate thereafter")],
        68: [("C68", 32, "Preferred return accrued"), ("D68", 14, "Opening capital and unpaid preference multiplied by monthly rate")],
        69: [("C69", 32, "Preferred return paid"), ("D69", 14, "Populated with Tier 2 in Step 9")],
        70: [("C70", 37, "Ending unpaid preferred return"), ("D70", 14, "Opening balance plus accrual less payment")],
        71: [("C71", 37, "Preferred-return balance check"), ("D71", 14, "Ending balance must not be negative")],
        73: [("C73", 9, "Tier 1: return of capital")],
        74: [("C74", 31, "Tier 1 line"), ("D74", 31, "Calculation")],
        75: [("C75", 32, "Cash-flow date"), ("D75", 14, "Linked from capital-account schedule")],
        76: [("C76", 32, "Cash entering Tier 1"), ("D76", 14, "Positive JV cash available for distribution")],
        77: [("C77", 32, "LP capital before distribution"), ("D77", 14, "Opening LP capital plus current contribution")],
        78: [("C78", 32, "GP capital before distribution"), ("D78", 14, "Opening GP capital plus current contribution")],
        79: [("C79", 32, "LP capital returned"), ("D79", 14, "Pro rata share of Tier 1 capital return")],
        80: [("C80", 32, "GP capital returned"), ("D80", 14, "Pro rata share of Tier 1 capital return")],
        81: [("C81", 37, "Cash remaining after Tier 1"), ("D81", 14, "Cash entering Tier 1 less total capital returned")],
        82: [("C82", 37, "Tier 1 allocation check"), ("D82", 14, "Partner capital returned less total Tier 1 allocation")],
        84: [("C84", 9, "Tier 2: LP preferred return")],
        85: [("C85", 31, "Tier 2 line"), ("D85", 31, "Calculation")],
        86: [("C86", 32, "Cash-flow date"), ("D86", 14, "Linked from preferred-return schedule")],
        87: [("C87", 32, "Cash entering Tier 2"), ("D87", 14, "Cash remaining after Tier 1")],
        88: [("C88", 32, "Opening unpaid preferred return"), ("D88", 14, "Balance carried from the prior period")],
        89: [("C89", 32, "Preferred return accrued"), ("D89", 14, "Current-period preferred-return accrual")],
        90: [("C90", 32, "Preferred return paid"), ("D90", 14, "Lesser of cash entering Tier 2 and preference due")],
        91: [("C91", 37, "Cash remaining after Tier 2"), ("D91", 14, "Cash carried into the GP catch-up tier")],
        92: [("C92", 37, "Tier 2 allocation check"), ("D92", 14, "Preference paid cannot exceed cash or preference due")],
        94: [("C94", 9, "Tier 3: GP catch-up")],
        95: [("C95", 32, "GP target share of cumulative profit"), ("F95", 14, "Catch-up target after the LP preferred return")],
        96: [("C96", 31, "Tier 3 line"), ("D96", 31, "Calculation")],
        97: [("C97", 32, "Cash-flow date"), ("D97", 14, "Linked from Tier 2")],
        98: [("C98", 32, "Cash entering Tier 3"), ("D98", 14, "Cash remaining after the LP preferred return")],
        99: [("C99", 32, "Cumulative LP profit before catch-up"), ("D99", 14, "LP preferred-return distributions through the current period")],
        100: [("C100", 32, "Opening cumulative GP profit"), ("D100", 14, "Prior GP catch-up and promote distributions")],
        101: [("C101", 32, "GP catch-up required"), ("D101", 14, "Amount required for the GP to reach its target profit share")],
        102: [("C102", 32, "GP catch-up distribution"), ("D102", 14, "Lesser of available cash and required catch-up")],
        103: [("C103", 37, "Cash remaining after Tier 3"), ("D103", 14, "Cash carried into the first promote band")],
        104: [("C104", 37, "Cumulative GP profit after catch-up"), ("D104", 14, "Opening cumulative GP profit plus current catch-up")],
        105: [("C105", 37, "Tier 3 allocation check"), ("D105", 14, "Catch-up cannot exceed available cash or required catch-up")],
        107: [("C107", 9, "Tier 4 and Tier 5: promote distributions")],
        108: [("C108", 32, "LP XIRR hurdle"), ("F108", 14, "Tier 4 applies until the LP reaches this dated return")],
        109: [("C109", 32, "Tier 4 LP distribution share"), ("F109", 14, "LP share below the 12.0% hurdle")],
        110: [("C110", 32, "Tier 4 GP distribution share"), ("F110", 14, "GP promote share below the 12.0% hurdle")],
        111: [("C111", 32, "Tier 5 LP distribution share"), ("F111", 14, "LP share above the 12.0% hurdle")],
        112: [("C112", 32, "Tier 5 GP distribution share"), ("F112", 14, "GP promote share above the 12.0% hurdle")],
        114: [("C114", 31, "Promote line"), ("D114", 31, "Calculation")],
        115: [("C115", 32, "Cash-flow date"), ("D115", 14, "Linked from Tier 3")],
        116: [("C116", 32, "Cash entering Tier 4"), ("D116", 14, "Cash remaining after the GP catch-up")],
        117: [("C117", 32, "LP cash flow before promote"), ("D117", 14, "LP contribution, capital return and preferred return")],
        118: [("C118", 32, "LP cash required to hurdle"), ("D118", 14, "Additional current-date LP cash required for a 12.0% XIRR")],
        119: [("C119", 32, "Total Tier 4 distribution"), ("D119", 14, "Cash allocated before the LP reaches the hurdle")],
        120: [("C120", 32, "LP Tier 4 distribution"), ("D120", 14, "Tier 4 total multiplied by the LP share")],
        121: [("C121", 32, "GP Tier 4 distribution"), ("D121", 14, "Tier 4 total multiplied by the GP share")],
        122: [("C122", 37, "Cash remaining after Tier 4"), ("D122", 14, "Cash allocated through Tier 5")],
        123: [("C123", 32, "LP Tier 5 distribution"), ("D123", 14, "Residual cash multiplied by the LP share")],
        124: [("C124", 32, "GP Tier 5 distribution"), ("D124", 14, "Residual cash multiplied by the GP share")],
        125: [("C125", 37, "LP total period cash flow"), ("D125", 14, "LP cash flow after all waterfall tiers")],
        126: [("C126", 37, "GP total period cash flow"), ("D126", 14, "GP cash flow after all waterfall tiers")],
        127: [("C127", 37, "Promote allocation check"), ("D127", 14, "Tier 4 and Tier 5 distributions less cash entering Tier 4")],
        129: [("C129", 9, "JV and partner returns")],
        130: [("C130", 31, "Metric"), ("D130", 31, "Total JV"), ("F130", 31, "LP"), ("G130", 31, "GP")],
        131: [("C131", 32, "Total contributions")],
        132: [("C132", 32, "Total distributions")],
        133: [("C133", 37, "Net profit")],
        134: [("C134", 37, "XIRR")],
        135: [("C135", 37, "Equity multiple")],
        136: [("C136", 32, "Share of total JV profit")],
        137: [("C137", 32, "GP catch-up distributions")],
        138: [("C138", 32, "GP Tier 4 distributions")],
        139: [("C139", 32, "GP Tier 5 distributions")],
        140: [("C140", 37, "GP total profit distributions")],
        141: [("C141", 37, "GP promote above ownership share")],
        142: [("C142", 37, "Partner distribution check")],
        144: [("C144", 9, "Final liquidation clawback")],
        145: [("C145", 31, "Metric"), ("G145", 31, "Result")],
        146: [("C146", 32, "GP promote distributions received"), ("D146", 14, "Catch-up and promote before clawback")],
        147: [("C147", 32, "Maximum permitted GP profit share"), ("D147", 14, "0% below preference, 20% below hurdle, 30% above")],
        148: [("C148", 32, "Maximum permitted GP profit"), ("D148", 14, "Whole-deal profit multiplied by the permitted share")],
        149: [("C149", 37, "GP clawback payable to LP"), ("D149", 14, "Excess GP profit, capped at promote received")],
        150: [("C150", 37, "Clawback cap check"), ("D150", 14, "Clawback less promote distributions received")],
        152: [("C152", 31, "Post-clawback cash-flow line"), ("D152", 31, "Calculation")],
        153: [("C153", 32, "Cash-flow date"), ("D153", 14, "Linked dates")],
        154: [("C154", 37, "LP cash flow after clawback"), ("D154", 14, "Adds final clawback received")],
        155: [("C155", 37, "GP cash flow after clawback"), ("D155", 14, "Deducts final clawback paid")],
        157: [("C157", 9, "Partner returns after clawback")],
        158: [("C158", 31, "Metric"), ("F158", 31, "LP"), ("G158", 31, "GP")],
        159: [("C159", 32, "Total distributions")],
        160: [("C160", 32, "Net profit")],
        161: [("C161", 37, "XIRR")],
        162: [("C162", 37, "Equity multiple")],
        163: [("C163", 32, "Share of total JV profit")],
        164: [("C164", 37, "Post-clawback profit check")],
    }

    for row_number, cells in rows.items():
        row = ET.SubElement(data, f"{{{MAIN}}}row", {"r": str(row_number)})
        for ref, style, value in cells:
            row.append(inline_cell(ref, style, value))

    row31 = next(row for row in data if row.attrib["r"] == "31")
    row31.append(numeric_cell("D31", 78, 0.25))
    row32 = next(row for row in data if row.attrib["r"] == "32")
    row32.append(numeric_cell("D32", 97, 55184.5897861639))
    row41 = next(row for row in data if row.attrib["r"] == "41")
    row41.append(numeric_cell("D41", 78, 0.90))
    row42 = next(row for row in data if row.attrib["r"] == "42")
    row42.append(numeric_cell("D42", 78, 0.10))
    row60 = next(row for row in data if row.attrib["r"] == "60")
    row60.append(numeric_cell("D60", 78, 0.08))
    monthly_preferred_rate = (1.08 ** (1 / 12)) - 1
    row61 = next(row for row in data if row.attrib["r"] == "61")
    row61.append(numeric_cell("D61", 51, monthly_preferred_rate, "(1+D60)^(1/12)-1"))
    row95 = next(row for row in data if row.attrib["r"] == "95")
    row95.append(numeric_cell("D95", 78, 0.20))
    for row_number, value in ((108, 0.12), (109, 0.80), (110, 0.20), (111, 0.70), (112, 0.30)):
        row = next(item for item in data if item.attrib["r"] == str(row_number))
        row.append(numeric_cell(f"D{row_number}", 78, value))

    schedule_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {"35", "36", "37", "38"}}
    for offset, (source_column, date_value, cash_flow) in enumerate(zip(source_columns, dates, cash_flows)):
        target_column = column_name(6 + offset)
        schedule_rows["35"].append(inline_cell(f"{target_column}35", 31, "Acquisition" if offset == 0 else f"Month {offset}"))
        schedule_rows["36"].append(numeric_cell(f"{target_column}36", 137 if offset == 0 else 134, date_value, f"Returns!{source_column}40"))
        schedule_rows["37"].append(numeric_cell(f"{target_column}37", 113 if offset == 0 else 126, cash_flow, f"Returns!{source_column}46"))
        if offset == 0:
            illustrative_value = cash_flow
            formula = f"={target_column}37"
        elif offset == len(cash_flows) - 1:
            illustrative_value = 55184.5897861639
            formula = "=$D$32"
        else:
            illustrative_value = cash_flow * 1.25 if cash_flow > 0 else cash_flow
            formula = f"=IF({target_column}37>0,{target_column}37*(1+$D$31),{target_column}37)"
        schedule_rows["38"].append(numeric_cell(f"{target_column}38", 50, illustrative_value, formula.lstrip("=")))

    capital_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {str(number) for number in range(44, 58)}}
    lp_balance = 0.0
    gp_balance = 0.0
    for offset in range(len(source_columns)):
        target_column = column_name(6 + offset)
        prior_column = column_name(5 + offset) if offset > 0 else None
        date_value = dates[offset]
        selected_cash_flow = cash_flows[offset]
        if offset == 0:
            selected_cash_flow = cash_flows[offset]
        elif offset == len(cash_flows) - 1:
            selected_cash_flow = 55184.5897861639
        elif cash_flows[offset] > 0:
            selected_cash_flow = cash_flows[offset] * 1.25
        capital_call = max(-selected_cash_flow, 0)
        cash_available = max(selected_cash_flow, 0)
        lp_contribution = capital_call * 0.90
        gp_contribution = capital_call * 0.10

        lp_opening = lp_balance
        gp_opening = gp_balance
        lp_capital_before_return = lp_opening + lp_contribution
        gp_capital_before_return = gp_opening + gp_contribution
        total_capital_before_return = lp_capital_before_return + gp_capital_before_return
        total_capital_return = min(cash_available, total_capital_before_return)
        lp_capital_return = 0 if total_capital_before_return == 0 else total_capital_return * lp_capital_before_return / total_capital_before_return
        gp_capital_return = total_capital_return - lp_capital_return
        lp_closing = max(lp_capital_before_return - lp_capital_return, 0)
        gp_closing = max(gp_capital_before_return - gp_capital_return, 0)

        capital_rows["44"].append(inline_cell(f"{target_column}44", 31, "Acquisition" if offset == 0 else f"Month {offset}"))
        capital_rows["45"].append(numeric_cell(f"{target_column}45", 137 if offset == 0 else 134, date_value, f"{target_column}36"))
        capital_rows["46"].append(numeric_cell(f"{target_column}46", 50, selected_cash_flow, f"{target_column}38"))
        capital_rows["47"].append(numeric_cell(f"{target_column}47", 50, capital_call, f"MAX(-{target_column}46,0)"))
        capital_rows["48"].append(numeric_cell(f"{target_column}48", 50, cash_available, f"MAX({target_column}46,0)"))
        capital_rows["49"].append(numeric_cell(f"{target_column}49", 50, lp_contribution, f"{target_column}47*$D$41"))
        capital_rows["50"].append(numeric_cell(f"{target_column}50", 50, gp_contribution, f"{target_column}47*$D$42"))
        capital_rows["51"].append(numeric_cell(f"{target_column}51", 50, lp_opening, "0" if offset == 0 else f"{prior_column}53"))
        capital_rows["52"].append(numeric_cell(f"{target_column}52", 50, lp_capital_return, f"IF(({target_column}51+{target_column}49+{target_column}54+{target_column}50)=0,0,MIN({target_column}48,{target_column}51+{target_column}49+{target_column}54+{target_column}50)*({target_column}51+{target_column}49)/({target_column}51+{target_column}49+{target_column}54+{target_column}50))"))
        capital_rows["53"].append(numeric_cell(f"{target_column}53", 50, lp_closing, f"MAX({target_column}51+{target_column}49-{target_column}52,0)"))
        capital_rows["54"].append(numeric_cell(f"{target_column}54", 50, gp_opening, "0" if offset == 0 else f"{prior_column}56"))
        capital_rows["55"].append(numeric_cell(f"{target_column}55", 50, gp_capital_return, f"MIN({target_column}48,{target_column}51+{target_column}49+{target_column}54+{target_column}50)-{target_column}52"))
        capital_rows["56"].append(numeric_cell(f"{target_column}56", 50, gp_closing, f"MAX({target_column}54+{target_column}50-{target_column}55,0)"))
        capital_rows["57"].append(numeric_cell(f"{target_column}57", 26, 0, f"{target_column}49+{target_column}50-{target_column}47"))
        lp_balance = lp_closing
        gp_balance = gp_closing

    preferred_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {str(number) for number in range(62, 72)}}
    lp_balance = 0.0
    gp_balance = 0.0
    unpaid_preferred = 0.0
    for offset in range(len(source_columns)):
        target_column = column_name(6 + offset)
        prior_column = column_name(5 + offset) if offset > 0 else None
        selected_cash_flow = cash_flows[offset]
        if offset == len(cash_flows) - 1:
            selected_cash_flow = 55184.5897861639
        elif offset > 0 and cash_flows[offset] > 0:
            selected_cash_flow = cash_flows[offset] * 1.25
        capital_call = max(-selected_cash_flow, 0)
        lp_contribution = capital_call * 0.90
        opening_capital = lp_balance
        period_rate = 0.0 if offset == 0 else monthly_preferred_rate
        accrued_preferred = (opening_capital + unpaid_preferred) * period_rate

        gp_opening = gp_balance
        gp_contribution = capital_call * 0.10
        cash_available = max(selected_cash_flow, 0)
        lp_capital_before_return = opening_capital + lp_contribution
        gp_capital_before_return = gp_opening + gp_contribution
        total_capital_before_return = lp_capital_before_return + gp_capital_before_return
        total_capital_return = min(cash_available, total_capital_before_return)
        lp_capital_return = 0 if total_capital_before_return == 0 else total_capital_return * lp_capital_before_return / total_capital_before_return
        gp_capital_return = total_capital_return - lp_capital_return
        cash_remaining_after_tier1 = cash_available - total_capital_return
        preferred_due = unpaid_preferred + accrued_preferred
        preferred_paid = min(cash_remaining_after_tier1, preferred_due)
        ending_preferred = max(preferred_due - preferred_paid, 0)

        preferred_rows["62"].append(inline_cell(f"{target_column}62", 31, "Acquisition" if offset == 0 else f"Month {offset}"))
        preferred_rows["63"].append(numeric_cell(f"{target_column}63", 137 if offset == 0 else 134, dates[offset], f"{target_column}45"))
        preferred_rows["64"].append(numeric_cell(f"{target_column}64", 50, opening_capital, f"{target_column}51"))
        preferred_rows["65"].append(numeric_cell(f"{target_column}65", 50, lp_contribution, f"{target_column}49"))
        preferred_rows["66"].append(numeric_cell(f"{target_column}66", 50, unpaid_preferred, "0" if offset == 0 else f"{prior_column}70"))
        preferred_rows["67"].append(numeric_cell(f"{target_column}67", 51, period_rate, "0" if offset == 0 else "$D$61"))
        preferred_rows["68"].append(numeric_cell(f"{target_column}68", 50, accrued_preferred, f"({target_column}64+{target_column}66)*{target_column}67"))
        preferred_rows["69"].append(numeric_cell(f"{target_column}69", 50, preferred_paid, f"MIN({target_column}81,{target_column}66+{target_column}68)"))
        preferred_rows["70"].append(numeric_cell(f"{target_column}70", 50, ending_preferred, f"MAX({target_column}66+{target_column}68-{target_column}69,0)"))
        preferred_rows["71"].append(numeric_cell(f"{target_column}71", 26, 0, f"MIN({target_column}70,0)"))

        lp_balance = max(lp_capital_before_return - lp_capital_return, 0)
        gp_balance = max(gp_capital_before_return - gp_capital_return, 0)
        unpaid_preferred = ending_preferred

    tier1_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {str(number) for number in range(74, 83)}}
    lp_balance = 0.0
    gp_balance = 0.0
    for offset in range(len(source_columns)):
        target_column = column_name(6 + offset)
        selected_cash_flow = cash_flows[offset]
        if offset == len(cash_flows) - 1:
            selected_cash_flow = 55184.5897861639
        elif offset > 0 and cash_flows[offset] > 0:
            selected_cash_flow = cash_flows[offset] * 1.25
        capital_call = max(-selected_cash_flow, 0)
        cash_available = max(selected_cash_flow, 0)
        lp_contribution = capital_call * 0.90
        gp_contribution = capital_call * 0.10
        lp_capital_before_return = lp_balance + lp_contribution
        gp_capital_before_return = gp_balance + gp_contribution
        total_capital_before_return = lp_capital_before_return + gp_capital_before_return
        total_capital_return = min(cash_available, total_capital_before_return)
        lp_capital_return = 0 if total_capital_before_return == 0 else total_capital_return * lp_capital_before_return / total_capital_before_return
        gp_capital_return = total_capital_return - lp_capital_return
        cash_remaining = cash_available - total_capital_return

        tier1_rows["74"].append(inline_cell(f"{target_column}74", 31, "Acquisition" if offset == 0 else f"Month {offset}"))
        tier1_rows["75"].append(numeric_cell(f"{target_column}75", 137 if offset == 0 else 134, dates[offset], f"{target_column}45"))
        tier1_rows["76"].append(numeric_cell(f"{target_column}76", 50, cash_available, f"{target_column}48"))
        tier1_rows["77"].append(numeric_cell(f"{target_column}77", 50, lp_capital_before_return, f"{target_column}51+{target_column}49"))
        tier1_rows["78"].append(numeric_cell(f"{target_column}78", 50, gp_capital_before_return, f"{target_column}54+{target_column}50"))
        tier1_rows["79"].append(numeric_cell(f"{target_column}79", 50, lp_capital_return, f"{target_column}52"))
        tier1_rows["80"].append(numeric_cell(f"{target_column}80", 50, gp_capital_return, f"{target_column}55"))
        tier1_rows["81"].append(numeric_cell(f"{target_column}81", 50, cash_remaining, f"{target_column}76-{target_column}79-{target_column}80"))
        tier1_rows["82"].append(numeric_cell(f"{target_column}82", 26, 0, f"{target_column}79+{target_column}80-MIN({target_column}76,{target_column}77+{target_column}78)"))

        lp_balance = max(lp_capital_before_return - lp_capital_return, 0)
        gp_balance = max(gp_capital_before_return - gp_capital_return, 0)

    tier2_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {str(number) for number in range(85, 93)}}
    lp_balance = 0.0
    gp_balance = 0.0
    unpaid_preferred = 0.0
    for offset in range(len(source_columns)):
        target_column = column_name(6 + offset)
        selected_cash_flow = cash_flows[offset]
        if offset == len(cash_flows) - 1:
            selected_cash_flow = 55184.5897861639
        elif offset > 0 and cash_flows[offset] > 0:
            selected_cash_flow = cash_flows[offset] * 1.25
        capital_call = max(-selected_cash_flow, 0)
        cash_available = max(selected_cash_flow, 0)
        lp_contribution = capital_call * 0.90
        gp_contribution = capital_call * 0.10
        opening_lp_capital = lp_balance
        period_rate = 0.0 if offset == 0 else monthly_preferred_rate
        accrued_preferred = (opening_lp_capital + unpaid_preferred) * period_rate
        lp_capital_before_return = opening_lp_capital + lp_contribution
        gp_capital_before_return = gp_balance + gp_contribution
        total_capital_before_return = lp_capital_before_return + gp_capital_before_return
        total_capital_return = min(cash_available, total_capital_before_return)
        lp_capital_return = 0 if total_capital_before_return == 0 else total_capital_return * lp_capital_before_return / total_capital_before_return
        gp_capital_return = total_capital_return - lp_capital_return
        cash_entering_tier2 = cash_available - total_capital_return
        preferred_due = unpaid_preferred + accrued_preferred
        preferred_paid = min(cash_entering_tier2, preferred_due)
        cash_remaining_tier2 = cash_entering_tier2 - preferred_paid
        ending_preferred = max(preferred_due - preferred_paid, 0)

        tier2_rows["85"].append(inline_cell(f"{target_column}85", 31, "Acquisition" if offset == 0 else f"Month {offset}"))
        tier2_rows["86"].append(numeric_cell(f"{target_column}86", 137 if offset == 0 else 134, dates[offset], f"{target_column}63"))
        tier2_rows["87"].append(numeric_cell(f"{target_column}87", 50, cash_entering_tier2, f"{target_column}81"))
        tier2_rows["88"].append(numeric_cell(f"{target_column}88", 50, unpaid_preferred, f"{target_column}66"))
        tier2_rows["89"].append(numeric_cell(f"{target_column}89", 50, accrued_preferred, f"{target_column}68"))
        tier2_rows["90"].append(numeric_cell(f"{target_column}90", 50, preferred_paid, f"{target_column}69"))
        tier2_rows["91"].append(numeric_cell(f"{target_column}91", 50, cash_remaining_tier2, f"{target_column}87-{target_column}90"))
        tier2_rows["92"].append(numeric_cell(f"{target_column}92", 26, 0, f"MAX({target_column}90-{target_column}87,0)+MAX({target_column}90-({target_column}88+{target_column}89),0)"))

        lp_balance = max(lp_capital_before_return - lp_capital_return, 0)
        gp_balance = max(gp_capital_before_return - gp_capital_return, 0)
        unpaid_preferred = ending_preferred

    tier3_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {str(number) for number in range(96, 106)}}
    lp_balance = 0.0
    gp_balance = 0.0
    unpaid_preferred = 0.0
    cumulative_lp_profit = 0.0
    cumulative_gp_catchup = 0.0
    gp_target_share = 0.20
    for offset in range(len(source_columns)):
        target_column = column_name(6 + offset)
        prior_column = column_name(5 + offset) if offset > 0 else None
        selected_cash_flow = cash_flows[offset]
        if offset == len(cash_flows) - 1:
            selected_cash_flow = 55184.5897861639
        elif offset > 0 and cash_flows[offset] > 0:
            selected_cash_flow = cash_flows[offset] * 1.25
        capital_call = max(-selected_cash_flow, 0)
        cash_available = max(selected_cash_flow, 0)
        lp_contribution = capital_call * 0.90
        gp_contribution = capital_call * 0.10
        opening_lp_capital = lp_balance
        period_rate = 0.0 if offset == 0 else monthly_preferred_rate
        accrued_preferred = (opening_lp_capital + unpaid_preferred) * period_rate
        lp_capital_before_return = opening_lp_capital + lp_contribution
        gp_capital_before_return = gp_balance + gp_contribution
        total_capital_before_return = lp_capital_before_return + gp_capital_before_return
        total_capital_return = min(cash_available, total_capital_before_return)
        lp_capital_return = 0 if total_capital_before_return == 0 else total_capital_return * lp_capital_before_return / total_capital_before_return
        gp_capital_return = total_capital_return - lp_capital_return
        cash_entering_tier2 = cash_available - total_capital_return
        preferred_due = unpaid_preferred + accrued_preferred
        preferred_paid = min(cash_entering_tier2, preferred_due)
        cash_entering_tier3 = cash_entering_tier2 - preferred_paid
        ending_preferred = max(preferred_due - preferred_paid, 0)
        cumulative_lp_profit += preferred_paid
        opening_gp_catchup = cumulative_gp_catchup
        gp_catchup_required = max(cumulative_lp_profit * gp_target_share / (1 - gp_target_share) - opening_gp_catchup, 0)
        gp_catchup_distribution = min(cash_entering_tier3, gp_catchup_required)
        cash_remaining_tier3 = cash_entering_tier3 - gp_catchup_distribution
        cumulative_gp_catchup += gp_catchup_distribution

        tier3_rows["96"].append(inline_cell(f"{target_column}96", 31, "Acquisition" if offset == 0 else f"Month {offset}"))
        tier3_rows["97"].append(numeric_cell(f"{target_column}97", 137 if offset == 0 else 134, dates[offset], f"{target_column}86"))
        tier3_rows["98"].append(numeric_cell(f"{target_column}98", 50, cash_entering_tier3, f"{target_column}91"))
        tier3_rows["99"].append(numeric_cell(f"{target_column}99", 50, cumulative_lp_profit, f"{target_column}90" if offset == 0 else f"{prior_column}99+{prior_column}120+{prior_column}123+{target_column}90"))
        tier3_rows["100"].append(numeric_cell(f"{target_column}100", 50, opening_gp_catchup, "0" if offset == 0 else f"{prior_column}104+{prior_column}121+{prior_column}124"))
        tier3_rows["101"].append(numeric_cell(f"{target_column}101", 50, gp_catchup_required, f"MAX({target_column}99*$D$95/(1-$D$95)-{target_column}100,0)"))
        tier3_rows["102"].append(numeric_cell(f"{target_column}102", 50, gp_catchup_distribution, f"MIN({target_column}98,{target_column}101)"))
        tier3_rows["103"].append(numeric_cell(f"{target_column}103", 50, cash_remaining_tier3, f"{target_column}98-{target_column}102"))
        tier3_rows["104"].append(numeric_cell(f"{target_column}104", 50, cumulative_gp_catchup, f"{target_column}100+{target_column}102"))
        tier3_rows["105"].append(numeric_cell(f"{target_column}105", 26, 0, f"MAX({target_column}102-{target_column}98,0)+MAX({target_column}102-{target_column}101,0)"))

        lp_balance = max(lp_capital_before_return - lp_capital_return, 0)
        gp_balance = max(gp_capital_before_return - gp_capital_return, 0)
        unpaid_preferred = ending_preferred

    promote_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {str(number) for number in range(114, 128)}}
    lp_balance = 0.0
    gp_balance = 0.0
    unpaid_preferred = 0.0
    cumulative_lp_profit = 0.0
    cumulative_gp_catchup = 0.0
    lp_total_cash_flows: list[float] = []
    gp_total_cash_flows: list[float] = []
    gp_catchup_cash_flows: list[float] = []
    gp_tier4_cash_flows: list[float] = []
    gp_tier5_cash_flows: list[float] = []
    promote_hurdle = 0.12
    tier4_lp_share = 0.80
    tier4_gp_share = 0.20
    tier5_lp_share = 0.70
    tier5_gp_share = 0.30
    base_date = dates[0]
    for offset in range(len(source_columns)):
        target_column = column_name(6 + offset)
        prior_column = column_name(5 + offset) if offset > 0 else None
        selected_cash_flow = cash_flows[offset]
        if offset == len(cash_flows) - 1:
            selected_cash_flow = 55184.5897861639
        elif offset > 0 and cash_flows[offset] > 0:
            selected_cash_flow = cash_flows[offset] * 1.25
        capital_call = max(-selected_cash_flow, 0)
        cash_available = max(selected_cash_flow, 0)
        lp_contribution = capital_call * 0.90
        gp_contribution = capital_call * 0.10
        opening_lp_capital = lp_balance
        period_rate = 0.0 if offset == 0 else monthly_preferred_rate
        accrued_preferred = (opening_lp_capital + unpaid_preferred) * period_rate
        lp_capital_before_return = opening_lp_capital + lp_contribution
        gp_capital_before_return = gp_balance + gp_contribution
        total_capital_before_return = lp_capital_before_return + gp_capital_before_return
        total_capital_return = min(cash_available, total_capital_before_return)
        lp_capital_return = 0 if total_capital_before_return == 0 else total_capital_return * lp_capital_before_return / total_capital_before_return
        gp_capital_return = total_capital_return - lp_capital_return
        cash_entering_tier2 = cash_available - total_capital_return
        preferred_due = unpaid_preferred + accrued_preferred
        preferred_paid = min(cash_entering_tier2, preferred_due)
        cash_entering_tier3 = cash_entering_tier2 - preferred_paid
        ending_preferred = max(preferred_due - preferred_paid, 0)
        cumulative_lp_profit += preferred_paid
        gp_catchup_required = max(cumulative_lp_profit * gp_target_share / (1 - gp_target_share) - cumulative_gp_catchup, 0)
        gp_catchup_distribution = min(cash_entering_tier3, gp_catchup_required)
        cash_entering_tier4 = cash_entering_tier3 - gp_catchup_distribution
        cumulative_gp_catchup += gp_catchup_distribution

        lp_cash_flow_before_promote = -lp_contribution + lp_capital_return + preferred_paid
        if offset == 0:
            lp_cash_required = max(-lp_cash_flow_before_promote, 0)
        else:
            prior_present_value = sum(
                cash_flow / ((1 + promote_hurdle) ** ((dates[index] - base_date) / 365))
                for index, cash_flow in enumerate(lp_total_cash_flows)
            )
            lp_cash_required = max(
                -prior_present_value * ((1 + promote_hurdle) ** ((dates[offset] - base_date) / 365)) - lp_cash_flow_before_promote,
                0,
            )
        total_tier4_distribution = min(cash_entering_tier4, lp_cash_required / tier4_lp_share)
        lp_tier4_distribution = total_tier4_distribution * tier4_lp_share
        gp_tier4_distribution = total_tier4_distribution * tier4_gp_share
        cash_remaining_tier4 = cash_entering_tier4 - total_tier4_distribution
        lp_tier5_distribution = cash_remaining_tier4 * tier5_lp_share
        gp_tier5_distribution = cash_remaining_tier4 * tier5_gp_share
        lp_total_period_cash_flow = lp_cash_flow_before_promote + lp_tier4_distribution + lp_tier5_distribution
        gp_total_period_cash_flow = -gp_contribution + gp_capital_return + gp_catchup_distribution + gp_tier4_distribution + gp_tier5_distribution

        promote_rows["114"].append(inline_cell(f"{target_column}114", 31, "Acquisition" if offset == 0 else f"Month {offset}"))
        promote_rows["115"].append(numeric_cell(f"{target_column}115", 137 if offset == 0 else 134, dates[offset], f"{target_column}97"))
        promote_rows["116"].append(numeric_cell(f"{target_column}116", 50, cash_entering_tier4, f"{target_column}103"))
        promote_rows["117"].append(numeric_cell(f"{target_column}117", 50, lp_cash_flow_before_promote, f"-{target_column}49+{target_column}79+{target_column}90"))
        if offset == 0:
            hurdle_formula = f"MAX(-{target_column}117,0)"
        else:
            hurdle_formula = f"MAX(-SUMPRODUCT($F$125:{prior_column}125/((1+$D$108)^(($F$115:{prior_column}115-$F$115)/365)))*(1+$D$108)^(({target_column}115-$F$115)/365)-{target_column}117,0)"
        promote_rows["118"].append(numeric_cell(f"{target_column}118", 50, lp_cash_required, hurdle_formula))
        promote_rows["119"].append(numeric_cell(f"{target_column}119", 50, total_tier4_distribution, f"MIN({target_column}116,{target_column}118/$D$109)"))
        promote_rows["120"].append(numeric_cell(f"{target_column}120", 50, lp_tier4_distribution, f"{target_column}119*$D$109"))
        promote_rows["121"].append(numeric_cell(f"{target_column}121", 50, gp_tier4_distribution, f"{target_column}119*$D$110"))
        promote_rows["122"].append(numeric_cell(f"{target_column}122", 50, cash_remaining_tier4, f"{target_column}116-{target_column}119"))
        promote_rows["123"].append(numeric_cell(f"{target_column}123", 50, lp_tier5_distribution, f"{target_column}122*$D$111"))
        promote_rows["124"].append(numeric_cell(f"{target_column}124", 50, gp_tier5_distribution, f"{target_column}122*$D$112"))
        promote_rows["125"].append(numeric_cell(f"{target_column}125", 50, lp_total_period_cash_flow, f"{target_column}117+{target_column}120+{target_column}123"))
        promote_rows["126"].append(numeric_cell(f"{target_column}126", 50, gp_total_period_cash_flow, f"-{target_column}50+{target_column}80+{target_column}102+{target_column}121+{target_column}124"))
        promote_rows["127"].append(numeric_cell(f"{target_column}127", 26, 0, f"{target_column}120+{target_column}121+{target_column}123+{target_column}124-{target_column}116"))

        lp_total_cash_flows.append(lp_total_period_cash_flow)
        gp_total_cash_flows.append(gp_total_period_cash_flow)
        gp_catchup_cash_flows.append(gp_catchup_distribution)
        gp_tier4_cash_flows.append(gp_tier4_distribution)
        gp_tier5_cash_flows.append(gp_tier5_distribution)
        lp_balance = max(lp_capital_before_return - lp_capital_return, 0)
        gp_balance = max(gp_capital_before_return - gp_capital_return, 0)
        unpaid_preferred = ending_preferred

    illustrative_cash_flows = []
    for offset, cash_flow in enumerate(cash_flows):
        if offset == 0:
            illustrative_cash_flows.append(cash_flow)
        elif offset == len(cash_flows) - 1:
            illustrative_cash_flows.append(55184.5897861639)
        elif cash_flow > 0:
            illustrative_cash_flows.append(cash_flow * 1.25)
        else:
            illustrative_cash_flows.append(cash_flow)

    def calculate_xirr(cash_flow_series: list[float]) -> float:
        base_date = dates[0]

        def xnpv(rate: float) -> float:
            return sum(
                cash_flow / ((1 + rate) ** ((date - base_date) / 365))
                for cash_flow, date in zip(cash_flow_series, dates)
            )

        lower, upper = -0.999, 10.0
        for _ in range(250):
            midpoint = (lower + upper) / 2
            if xnpv(midpoint) > 0:
                lower = midpoint
            else:
                upper = midpoint
        return (lower + upper) / 2

    total_contribution = -sum(value for value in illustrative_cash_flows if value < 0)
    total_distribution = sum(value for value in illustrative_cash_flows if value > 0)
    lp_contribution_total = -sum(value for value in lp_total_cash_flows if value < 0)
    lp_distribution_total = sum(value for value in lp_total_cash_flows if value > 0)
    gp_contribution_total = -sum(value for value in gp_total_cash_flows if value < 0)
    gp_distribution_total = sum(value for value in gp_total_cash_flows if value > 0)
    total_profit = total_distribution - total_contribution
    lp_profit = lp_distribution_total - lp_contribution_total
    gp_profit = gp_distribution_total - gp_contribution_total
    total_xirr = calculate_xirr(illustrative_cash_flows)
    lp_xirr = calculate_xirr(lp_total_cash_flows)
    gp_xirr = calculate_xirr(gp_total_cash_flows)
    total_equity_multiple = total_distribution / total_contribution
    lp_equity_multiple = lp_distribution_total / lp_contribution_total
    gp_equity_multiple = gp_distribution_total / gp_contribution_total
    gp_catchup_total = sum(gp_catchup_cash_flows)
    gp_tier4_total = sum(gp_tier4_cash_flows)
    gp_tier5_total = sum(gp_tier5_cash_flows)
    gp_total_profit_distributions = gp_catchup_total + gp_tier4_total + gp_tier5_total
    gp_promote_above_ownership = max(gp_profit - total_profit * 0.10, 0)

    returns_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {str(number) for number in range(130, 143)}}
    returns_rows["131"].append(numeric_cell("D131", 50, total_contribution, '-SUMIFS(F46:BN46,F46:BN46,"<0")'))
    returns_rows["131"].append(numeric_cell("F131", 50, lp_contribution_total, '-SUMIFS(F125:BN125,F125:BN125,"<0")'))
    returns_rows["131"].append(numeric_cell("G131", 50, gp_contribution_total, '-SUMIFS(F126:BN126,F126:BN126,"<0")'))
    returns_rows["132"].append(numeric_cell("D132", 50, total_distribution, 'SUMIFS(F46:BN46,F46:BN46,">0")'))
    returns_rows["132"].append(numeric_cell("F132", 50, lp_distribution_total, 'SUMIFS(F125:BN125,F125:BN125,">0")'))
    returns_rows["132"].append(numeric_cell("G132", 50, gp_distribution_total, 'SUMIFS(F126:BN126,F126:BN126,">0")'))
    returns_rows["133"].append(numeric_cell("D133", 50, total_profit, "D132-D131"))
    returns_rows["133"].append(numeric_cell("F133", 50, lp_profit, "F132-F131"))
    returns_rows["133"].append(numeric_cell("G133", 50, gp_profit, "G132-G131"))
    returns_rows["134"].append(numeric_cell("D134", 51, total_xirr, "XIRR(F46:BN46,F45:BN45)"))
    returns_rows["134"].append(numeric_cell("F134", 51, lp_xirr, "XIRR(F125:BN125,F115:BN115)"))
    returns_rows["134"].append(numeric_cell("G134", 51, gp_xirr, "XIRR(F126:BN126,F115:BN115)"))
    returns_rows["135"].append(numeric_cell("D135", 54, total_equity_multiple, "D132/D131"))
    returns_rows["135"].append(numeric_cell("F135", 54, lp_equity_multiple, "F132/F131"))
    returns_rows["135"].append(numeric_cell("G135", 54, gp_equity_multiple, "G132/G131"))
    returns_rows["136"].append(numeric_cell("D136", 51, 1.0, "1"))
    returns_rows["136"].append(numeric_cell("F136", 51, lp_profit / total_profit, "F133/D133"))
    returns_rows["136"].append(numeric_cell("G136", 51, gp_profit / total_profit, "G133/D133"))
    returns_rows["137"].append(numeric_cell("G137", 50, gp_catchup_total, "SUM(F102:BN102)"))
    returns_rows["138"].append(numeric_cell("G138", 50, gp_tier4_total, "SUM(F121:BN121)"))
    returns_rows["139"].append(numeric_cell("G139", 50, gp_tier5_total, "SUM(F124:BN124)"))
    returns_rows["140"].append(numeric_cell("G140", 50, gp_total_profit_distributions, "SUM(G137:G139)"))
    returns_rows["141"].append(numeric_cell("G141", 50, gp_promote_above_ownership, "MAX(G133-D133*$D$42,0)"))
    returns_rows["142"].append(numeric_cell("D142", 26, 0, "F132+G132-D132"))

    permitted_gp_share = 0.0 if lp_xirr < 0.08 else (0.20 if lp_xirr < 0.12 else 0.30)
    permitted_gp_profit = max(total_profit, 0) * permitted_gp_share
    gp_clawback = min(max(gp_total_profit_distributions - permitted_gp_profit, 0), gp_total_profit_distributions)

    clawback_rows = {row.attrib["r"]: row for row in data if row.attrib["r"] in {str(number) for number in range(146, 165)}}
    clawback_rows["146"].append(numeric_cell("G146", 50, gp_total_profit_distributions, "G140"))
    clawback_rows["147"].append(numeric_cell("G147", 51, permitted_gp_share, "IF(F134<$D$60,0,IF(F134<$D$108,$D$95,$D$112))"))
    clawback_rows["148"].append(numeric_cell("G148", 50, permitted_gp_profit, "MAX(D133,0)*G147"))
    clawback_rows["149"].append(numeric_cell("G149", 50, gp_clawback, "MIN(MAX(G146-G148,0),G146)"))
    clawback_rows["150"].append(numeric_cell("G150", 26, 0, "MAX(G149-G146,0)"))

    lp_after_clawback = lp_total_cash_flows.copy()
    gp_after_clawback = gp_total_cash_flows.copy()
    lp_after_clawback[-1] += gp_clawback
    gp_after_clawback[-1] -= gp_clawback
    for offset in range(len(dates)):
        target_column = column_name(6 + offset)
        final_adjustment = "+$G$149" if offset == len(dates) - 1 else ""
        gp_final_adjustment = "-$G$149" if offset == len(dates) - 1 else ""
        clawback_rows["153"].append(numeric_cell(f"{target_column}153", 137 if offset == 0 else 134, dates[offset], f"{target_column}115"))
        clawback_rows["154"].append(numeric_cell(f"{target_column}154", 50, lp_after_clawback[offset], f"{target_column}125{final_adjustment}"))
        clawback_rows["155"].append(numeric_cell(f"{target_column}155", 50, gp_after_clawback[offset], f"{target_column}126{gp_final_adjustment}"))

    lp_adjusted_distributions = sum(value for value in lp_after_clawback if value > 0)
    gp_adjusted_distributions = sum(value for value in gp_after_clawback if value > 0)
    lp_adjusted_profit = sum(lp_after_clawback)
    gp_adjusted_profit = sum(gp_after_clawback)
    lp_adjusted_xirr = calculate_xirr(lp_after_clawback)
    gp_adjusted_xirr = calculate_xirr(gp_after_clawback)
    lp_adjusted_multiple = lp_adjusted_distributions / -sum(value for value in lp_after_clawback if value < 0)
    gp_adjusted_multiple = gp_adjusted_distributions / -sum(value for value in gp_after_clawback if value < 0)
    clawback_rows["159"].append(numeric_cell("F159", 50, lp_adjusted_distributions, 'SUMIFS(F154:BN154,F154:BN154,">0")'))
    clawback_rows["159"].append(numeric_cell("G159", 50, gp_adjusted_distributions, 'SUMIFS(F155:BN155,F155:BN155,">0")'))
    clawback_rows["160"].append(numeric_cell("F160", 50, lp_adjusted_profit, "SUM(F154:BN154)"))
    clawback_rows["160"].append(numeric_cell("G160", 50, gp_adjusted_profit, "SUM(F155:BN155)"))
    clawback_rows["161"].append(numeric_cell("F161", 51, lp_adjusted_xirr, "XIRR(F154:BN154,F153:BN153)"))
    clawback_rows["161"].append(numeric_cell("G161", 51, gp_adjusted_xirr, "XIRR(F155:BN155,F153:BN153)"))
    clawback_rows["162"].append(numeric_cell("F162", 54, lp_adjusted_multiple, 'SUMIFS(F154:BN154,F154:BN154,">0")/-SUMIFS(F154:BN154,F154:BN154,"<0")'))
    clawback_rows["162"].append(numeric_cell("G162", 54, gp_adjusted_multiple, 'SUMIFS(F155:BN155,F155:BN155,">0")/-SUMIFS(F155:BN155,F155:BN155,"<0")'))
    clawback_rows["163"].append(numeric_cell("F163", 51, lp_adjusted_profit / total_profit, "F160/D133"))
    clawback_rows["163"].append(numeric_cell("G163", 51, gp_adjusted_profit / total_profit, "G160/D133"))
    clawback_rows["164"].append(numeric_cell("D164", 26, 0, "F160+G160-D133"))

    ET.SubElement(root, f"{{{MAIN}}}mergeCells", {"count": "0"})
    ET.SubElement(
        root,
        f"{{{MAIN}}}pageMargins",
        {"left": "0.25", "right": "0.25", "top": "0.35", "bottom": "0.35", "header": "0.511811023622047", "footer": "0.511811023622047"},
    )
    ET.SubElement(
        root,
        f"{{{MAIN}}}pageSetup",
        {"paperSize": "1", "scale": "100", "fitToWidth": "1", "fitToHeight": "1", "pageOrder": "downThenOver", "orientation": "landscape", "blackAndWhite": "false", "draft": "false", "cellComments": "none", "horizontalDpi": "300", "verticalDpi": "300", "copies": "1"},
    )
    ET.SubElement(
        root,
        f"{{{MAIN}}}printOptions",
        {"headings": "false", "gridLines": "false", "gridLinesSet": "true", "horizontalCentered": "false", "verticalCentered": "false"},
    )
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    with ZipFile(SOURCE, "r") as source_zip:
        files = {name: source_zip.read(name) for name in source_zip.namelist()}

    workbook = ET.fromstring(files["xl/workbook.xml"])
    sheets = workbook.find(f"{{{MAIN}}}sheets")
    if sheets is None:
        raise RuntimeError("Workbook sheets collection is missing")
    if any(sheet.attrib.get("name") == "JV Waterfall" for sheet in sheets):
        raise RuntimeError("JV Waterfall already exists in source workbook")

    rels = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    used_rel_numbers = []
    for rel in rels:
        rid = rel.attrib.get("Id", "")
        if rid.startswith("rId") and rid[3:].isdigit():
            used_rel_numbers.append(int(rid[3:]))
    new_rid = f"rId{max(used_rel_numbers) + 1}"

    used_sheet_ids = [int(sheet.attrib["sheetId"]) for sheet in sheets]
    new_sheet_id = str(max(used_sheet_ids) + 1)
    new_sheet = ET.Element(
        f"{{{MAIN}}}sheet",
        {"name": "JV Waterfall", "sheetId": new_sheet_id, f"{{{REL_DOC}}}id": new_rid},
    )
    insert_at = next(i for i, sheet in enumerate(list(sheets)) if sheet.attrib.get("name") == "Returns") + 1
    sheets.insert(insert_at, new_sheet)

    ET.SubElement(
        rels,
        f"{{{REL_PKG}}}Relationship",
        {"Id": new_rid, "Type": f"{REL_DOC}/worksheet", "Target": "worksheets/sheet11.xml"},
    )

    content_types = ET.fromstring(files["[Content_Types].xml"])
    ET.SubElement(
        content_types,
        f"{{{CONTENT}}}Override",
        {"PartName": "/xl/worksheets/sheet11.xml", "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"},
    )

    files["xl/workbook.xml"] = ET.tostring(workbook, encoding="utf-8", xml_declaration=True)
    files["xl/_rels/workbook.xml.rels"] = ET.tostring(rels, encoding="utf-8", xml_declaration=True)
    files["[Content_Types].xml"] = ET.tostring(content_types, encoding="utf-8", xml_declaration=True)
    source_columns, dates, cash_flows = source_returns(files)
    waterfall_sheet = build_sheet(source_columns, dates, cash_flows)
    files["xl/worksheets/sheet11.xml"] = waterfall_sheet
    add_jv_summary(files, waterfall_sheet)
    add_jv_sensitivities(files, dates, cash_flows)
    add_jv_investment_memo(files, waterfall_sheet)
    add_jv_checks(files)
    add_jv_guide(files)

    with ZipFile(OUTPUT, "w", compression=ZIP_DEFLATED) as output_zip:
        for name, payload in files.items():
            info = ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            output_zip.writestr(info, payload)

    print(OUTPUT)


if __name__ == "__main__":
    main()
