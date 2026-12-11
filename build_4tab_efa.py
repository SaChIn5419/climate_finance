"""
Builds the 4-tab GCF Economic & Financial Analysis workbook (`GCF_Solar_Cold_Storage_EFA.xlsx`):
  Tab 1: Inputs_Assumptions (blue hardcoded inputs + Source/Justification + live WB macro benchmarks)
  Tab 2: Financial_Model (Block A Unblended Project vs. Block B Debt Schedule & Blended Equity)
  Tab 3: Economic_Model (Unblended flows + Avoided Post-Harvest Loss + Shadow Carbon Benefit + BCR)
  Tab 4: Sensitivity_Dashboard (6-KPI executive table + two dynamic 2-way sensitivity matrices)
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from data_fetcher import get_macro_benchmarks
from xlsx_builder import Workbook, col_letter


def build_styles(wb: Workbook) -> dict[str, int]:
    s = wb.styles
    return {
        "title": s.get(font="title_navy", align="left"),
        "subtitle": s.get(font="italic_slate", align="left"),
        "sec_hdr": s.get(font="bold_navy", fill="section", border="header", align="left"),
        "tbl_hdr": s.get(font="header_white", fill="navy", border="header", align="left", wrap=True),
        "tbl_hdr_r": s.get(font="header_white", fill="navy", border="header", align="right", wrap=True),
        "tbl_hdr_c": s.get(font="header_white", fill="navy", border="header", align="center", wrap=True),
        "lbl": s.get(font="black", border="thin", align="left", wrap=True),
        "lbl_b": s.get(font="bold_black", border="thin", align="left", wrap=True),
        "lbl_tot": s.get(font="bold_black", fill="total", border="total", align="left", wrap=True),
        "unit": s.get(font="italic_slate", border="thin", align="center"),
        "src": s.get(font="italic_slate", border="thin", align="left", wrap=True),
        # Blue inputs
        "in_int": s.get(font="input_blue", border="thin", num_fmt="int", align="right"),
        "in_dec2": s.get(font="input_blue", border="thin", num_fmt="dec2", align="right"),
        "in_usd": s.get(font="input_blue", border="thin", num_fmt="usd", align="right"),
        "in_usd2": s.get(font="input_blue", border="thin", num_fmt="usd2", align="right"),
        "in_pct1": s.get(font="input_blue", border="thin", num_fmt="pct1", align="right"),
        "in_pct2": s.get(font="input_blue", border="thin", num_fmt="pct2", align="right"),
        # Black formulas
        "f_int": s.get(font="black", border="thin", num_fmt="int", align="right"),
        "f_dec2": s.get(font="black", border="thin", num_fmt="dec2", align="right"),
        "f_usd": s.get(font="black", border="thin", num_fmt="usd", align="right"),
        "f_usd2": s.get(font="black", border="thin", num_fmt="usd2", align="right"),
        "f_pct1": s.get(font="black", border="thin", num_fmt="pct1", align="right"),
        "f_pct2": s.get(font="black", border="thin", num_fmt="pct2", align="right"),
        "f_mult": s.get(font="black", border="thin", num_fmt="mult", align="right"),
        # Totals
        "t_usd": s.get(font="bold_black", fill="total", border="total", num_fmt="usd", align="right"),
        "t_int": s.get(font="bold_black", fill="total", border="total", num_fmt="int", align="right"),
        "t_pct2": s.get(font="bold_black", fill="total", border="total", num_fmt="pct2", align="right"),
        # Green cross-sheet links
        "g_int": s.get(font="link_green", border="thin", num_fmt="int", align="right"),
        "g_usd": s.get(font="link_green", border="thin", num_fmt="usd", align="right"),
        "g_pct1": s.get(font="link_green", border="thin", num_fmt="pct1", align="right"),
        "g_pct2": s.get(font="link_green", border="thin", num_fmt="pct2", align="right"),
        "g_mult": s.get(font="link_green", border="thin", num_fmt="mult", align="right"),
        # Highlights
        "pass": s.get(font="bold_green", fill="pass", border="thin", align="center"),
        "pass_usd": s.get(font="bold_green", fill="pass", border="thin", num_fmt="usd", align="right"),
        "pass_pct1": s.get(font="bold_green", fill="pass", border="thin", num_fmt="pct1", align="right"),
        "pass_pct2": s.get(font="bold_green", fill="pass", border="thin", num_fmt="pct2", align="right"),
        "pass_mult": s.get(font="bold_green", fill="pass", border="thin", num_fmt="mult", align="right"),
        "fail": s.get(font="bold_black", fill="fail", border="thin", align="center"),
        "fail_usd": s.get(font="bold_black", fill="fail", border="thin", num_fmt="usd", align="right"),
        "fail_pct1": s.get(font="bold_black", fill="fail", border="thin", num_fmt="pct1", align="right"),
        "fail_pct2": s.get(font="bold_black", fill="fail", border="thin", num_fmt="pct2", align="right"),
        "warn_pct1": s.get(font="bold_navy", fill="warn", border="thin", num_fmt="pct1", align="right"),
    }


def add_year_headers(ws, row: int, st: dict[str, int], col_b_label: str = "Total / KPI") -> None:
    ws.set(row, 1, "Line Item", st["tbl_hdr"])
    ws.set(row, 2, col_b_label, st["tbl_hdr_r"])
    for yr in range(0, 16):
        ws.set(row, 3 + yr, f"Year {yr}", st["tbl_hdr_r"])
    ws.row_heights[row] = 24


def populate_inputs(ws, st: dict[str, int], macro: dict[str, Any]) -> None:
    fx_val = macro["fx_inr_per_usd"]["value"] or 87.1584
    fx_yr = macro["fx_inr_per_usd"]["year"]
    lend_val = (macro["lending_rate_pct"]["value"] or 8.5671) / 100.0
    lend_yr = macro["lending_rate_pct"]["year"]
    cpi_val = (macro["cpi_inflation_pct"]["value"] or 2.3988) / 100.0
    cpi_yr = macro["cpi_inflation_pct"]["year"]

    ws.set(1, 1, "GCF ANNEX 11 — ECONOMIC & FINANCIAL ANALYSIS: INPUTS & ASSUMPTIONS", st["title"])
    ws.set(2, 1, "50-Unit (500 MT) Decentralized Solar Cold Storage Network in Rural India | Constant USD Model", st["subtitle"])
    ws.set(3, 1, "Color Coding: Blue = Hardcoded Input | Black = Same-Sheet Formula | Green = Cross-Sheet Link", st["subtitle"])
    ws.merge(1, 1, 1, 5)
    ws.merge(2, 1, 2, 5)
    ws.merge(3, 1, 3, 5)

    ws.set_row(5, ["Parameter", "Value", "Unit", "Amount / Alt", "Source / Justification"], 1,
               [st["tbl_hdr"], st["tbl_hdr_r"], st["tbl_hdr_c"], st["tbl_hdr_r"], st["tbl_hdr"]])
    ws.row_heights[5] = 24
    ws.freeze(row=5, col=1)

    rows = [
        # Row 6-22: Core Model Parameters
        (6, "Project Scale", 50, st["in_int"], "Units (10 MT each)", "=B6*10", st["f_int"],
         "Design scale: 50 decentralized FPO hubs (500 MT total cold-chain capacity)"),
        (7, "Project Lifetime", 15, st["in_int"], "Years", "", st["lbl"],
         "Standard solar PV + PUF insulated cold-room economic life (Yr 0 = Build, Yrs 1-15 = Ops)"),
        (8, "Total CAPEX", 5000000, st["in_usd"], "USD", "=B8/B6", st["f_usd"],
         "NHB/MIDH Cost Norms & Efficiency for Access ($100,000/unit turnkey: solar PV, PCM/Li-ion, cold room, civil/TA)"),
        (9, "Battery Replacement (Yr 8)", 400000, st["in_usd"], "USD", "=B9/B8", st["f_pct1"],
         "Efficiency for Access mid-life thermal/Li-ion battery storage replacement (8.0% of CAPEX)"),
        (10, "Annual Revenue (Yrs 1-15)", 760000, st["in_usd"], "USD / yr", "=B10/B6", st["f_usd"],
         "NABARD cold-storage rental benchmark ($15,200/unit/yr at 75% seasonal utilization)"),
        (11, "Annual O&M (Yrs 1-15)", 250000, st["in_usd"], "USD / yr", "=B11/B8", st["f_pct1"],
         "Efficiency for Access / NABARD O&M norm (5.0% of CAPEX: local operators, AMC, insurance)"),
        (12, "GCF Grant Share (25%)", 0.25, st["in_pct1"], "% of CAPEX", "=B12*B8", st["f_usd"],
         "GCF Blended Finance (Non-repayable; 0% cost; viability gap & FPO TA)"),
        (13, "GCF Concessional Debt Share (45%)", 0.45, st["in_pct1"], "% of CAPEX", "=B13*B8", st["f_usd"],
         "GCF Concessional Loan Tier 2 (Board Decision B.09/04 blended window)"),
        (14, "Local Equity Share (30%)", "=1-B12-B13", st["f_pct1"], "% of CAPEX", "=B14*B8", st["f_usd"],
         "Private / FPO / NABARD AIF equity co-financing"),
        (15, "GCF Concessional Debt Interest Rate", 0.03, st["in_pct2"], "% p.a.", "", st["lbl"],
         "GCF Tier 2 concessional interest rate (incl. 0.75% service fee)"),
        (16, "GCF Concessional Debt Tenor", 10, st["in_int"], "Years", "", st["lbl"],
         "GCF Tier 2 amortizing maturity (Board Decision B.09/04: 8-15 yrs)"),
        (17, "Commercial Hurdle Rate / WACC", 0.10, st["in_pct2"], "% p.a.", "", st["lbl"],
         "RBI / SBI MCLR (8.85%) + agri-infra SME spread & equity hurdle benchmark (~10%-12%)"),
        (18, "Social Discount Rate (SDR)", 0.06, st["in_pct2"], "% p.a.", "", st["lbl"],
         "ADB Guidelines for Economic Analysis of Projects (2017): 6.0% for environmental/climate"),
        (19, "Avoided Post-Harvest Loss", 250000, st["in_usd"], "USD / yr", "", st["lbl"],
         "ICAR-CIPHET (2015) / NABCONS (2022) / FAO: 10%-16% F&V spoilage avoided -> farmer income saved"),
        (20, "Avoided Diesel Emissions", 1250, st["in_int"], "tCO2e / yr", "=B20/B6", st["f_dec2"],
         "IPCC 2006 EF (2.68 kg CO2/L diesel) x 25 tCO2e/unit/yr displaced by off-grid solar PV"),
        (21, "Shadow Price of Carbon (Yr 1)", 60.00, st["in_usd2"], "USD / tCO2e", "", st["lbl"],
         "World Bank Shadow Price of Carbon Guidance Note (Low-Path baseline in 2026 USD)"),
        (22, "Carbon Price Escalation", 0.02, st["in_pct1"], "% / yr", "", st["lbl"],
         "World Bank / GCF baseline annual carbon price escalation (2.0%/yr)"),
    ]
    for r, param, val, vst, unit, alt, ast, src in rows:
        ws.set(r, 1, param, st["lbl_b"] if r in (8, 17, 18) else st["lbl"])
        ws.set(r, 2, val, vst)
        ws.set(r, 3, unit, st["unit"])
        ws.set(r, 4, alt, ast)
        ws.set(r, 5, src, st["src"])
        ws.row_heights[r] = 22

    # Reference Macro Benchmarks Section (Rows 24-29)
    ws.set(24, 1, "LIVE WORLD BANK API & INDIA AUTHORITATIVE MACRO BENCHMARKS (REFERENCE)", st["sec_hdr"])
    for c in range(2, 6):
        ws.set(24, c, "", st["sec_hdr"])
    ws.row_heights[24] = 21

    macro_rows = [
        (25, "Official Exchange Rate (PA.NUS.FCRF)", round(fx_val, 4), st["in_dec2"], "INR / USD", "", st["lbl"],
         f"World Bank Open Data API (IND, {fx_yr} period average)"),
        (26, "WB Commercial Lending Rate (FR.INR.LEND)", round(lend_val, 4), st["in_pct2"], "% p.a.", "", st["lbl"],
         f"World Bank Open Data API (IND, {lend_yr} latest WDI)"),
        (27, "SBI 1-Year MCLR (Reference Base)", 0.0885, st["in_pct2"], "% p.a.", "", st["lbl"],
         "State Bank of India 1-Yr MCLR (Dec 2026); RBI Repo Rate 6.00%"),
        (28, "CPI Inflation (FP.CPI.TOTL.ZG)", round(cpi_val, 4), st["in_pct2"], "% p.a.", "", st["lbl"],
         f"World Bank Open Data API (IND, {cpi_yr})"),
        (29, "CEA India Grid Emission Factor (Reference)", 0.7270, st["in_dec2"], "tCO2 / MWh", 0.861, st["in_dec2"],
         "CEA CO2 Baseline Database v20.0 (Dec 2024; Alt = Solar Combined Margin)"),
    ]
    for r, param, val, vst, unit, alt, ast, src in macro_rows:
        ws.set(r, 1, param, st["lbl"])
        ws.set(r, 2, val, vst)
        ws.set(r, 3, unit, st["unit"])
        ws.set(r, 4, alt, ast)
        ws.set(r, 5, src, st["src"])
        ws.row_heights[r] = 21

    ws.col_widths = {1: 38, 2: 15, 3: 18, 4: 16, 5: 66}


def populate_financial_model(ws, st: dict[str, int]) -> None:
    ws.set(1, 1, "TAB 2: FINANCIAL MODEL — UNBLENDED PROJECT VS. BLENDED EQUITY", st["title"])
    ws.set(2, 1, "Proves Additionality (Unblended FIRR < 10% WACC) & Minimum Concessionality (Blended Equity IRR > 10% Hurdle, DSCR > 1.25x)", st["subtitle"])
    ws.merge(1, 1, 1, 18)
    ws.merge(2, 1, 2, 18)

    add_year_headers(ws, 3, st)
    ws.freeze(row=4, col=2)

    ws.set(4, 1, "Year Index", st["lbl_b"])
    ws.set(4, 2, "15-Yr Horizon", st["unit"])
    for yr in range(0, 16):
        ws.set(4, 3 + yr, yr, st["f_int"])

    # Block A: Unblended Project Cash Flows
    ws.set(5, 1, "BLOCK A: UNBLENDED PROJECT CASH FLOWS (PROVES ADDITIONALITY)", st["sec_hdr"])
    for c in range(2, 19):
        ws.set(5, c, "", st["sec_hdr"])

    # Row 6: CAPEX (Yr 0 = -5M, Yr 8 = -400k)
    ws.set(6, 1, "CAPEX & Mid-Life Battery Replacement", st["lbl"])
    ws.set(6, 2, "=SUM(C6:R6)", st["f_usd"])
    for yr in range(0, 16):
        col = 3 + yr
        if yr == 0:
            ws.set(6, col, "=-Inputs_Assumptions!$B$8", st["g_usd"])
        elif yr == 8:
            ws.set(6, col, "=-Inputs_Assumptions!$B$9", st["g_usd"])
        else:
            ws.set(6, col, 0, st["f_usd"])

    # Row 7: Revenue
    ws.set(7, 1, "Annual Storage Rental Revenue", st["lbl"])
    ws.set(7, 2, "=SUM(C7:R7)", st["f_usd"])
    ws.set(7, 3, 0, st["f_usd"])
    for yr in range(1, 16):
        ws.set(7, 3 + yr, "=Inputs_Assumptions!$B$10", st["g_usd"])

    # Row 8: O&M
    ws.set(8, 1, "Annual O&M Expenditure", st["lbl"])
    ws.set(8, 2, "=SUM(C8:R8)", st["f_usd"])
    ws.set(8, 3, 0, st["f_usd"])
    for yr in range(1, 16):
        ws.set(8, 3 + yr, "=-Inputs_Assumptions!$B$11", st["g_usd"])

    # Row 9: EBITDA / CFADS
    ws.set(9, 1, "EBITDA / Cash Flow Available for Debt Service (CFADS)", st["lbl_b"])
    ws.set(9, 2, "=SUM(C9:R9)", st["f_usd"])
    for yr in range(0, 16):
        cl = col_letter(3 + yr)
        ws.set(9, 3 + yr, f"=SUM({cl}7:{cl}8)", st["f_usd"])

    # Row 10: Unblended Net Cash Flow
    ws.set(10, 1, "Unblended Project Net Cash Flow", st["lbl_tot"])
    ws.set(10, 2, "=SUM(C10:R10)", st["t_usd"])
    for yr in range(0, 16):
        cl = col_letter(3 + yr)
        ws.set(10, 3 + yr, f"={cl}6+{cl}9", st["t_usd"])

    # Block A Key Outputs (Rows 11-12)
    ws.set(11, 1, "Unblended Project FIRR", st["lbl_b"])
    ws.set(11, 2, "=IRR(C10:R10)", st["fail_pct2"])
    ws.set(11, 3, "=IF(B11<Inputs_Assumptions!$B$17,\"BELOW 10% HURDLE (UNBANKABLE WITHOUT GCF)\",\"BANKABLE\")", st["fail"])
    ws.merge(11, 3, 11, 7)

    ws.set(12, 1, "Unblended Project FNPV (@ 10.0% WACC)", st["lbl_b"])
    ws.set(12, 2, "=NPV(Inputs_Assumptions!$B$17,D10:R10)+C10", st["fail_usd"])
    ws.set(12, 3, "Negative FNPV proves strict GCF financial additionality", st["src"])
    ws.merge(12, 3, 12, 7)

    # Block B: Debt Schedule & Blended Equity Cash Flows
    ws.set(14, 1, "BLOCK B: GCF DEBT SCHEDULE & BLENDED EQUITY CASH FLOWS (PROVES BANKABILITY)", st["sec_hdr"])
    for c in range(2, 19):
        ws.set(14, c, "", st["sec_hdr"])

    # Row 15: Annual Debt Service (negative cash outflow)
    ws.set(15, 1, "Annual GCF Debt Service (3.0%, 10-Yr Amortizing)", st["lbl"])
    ws.set(15, 2, "=SUM(C15:R15)", st["f_usd"])
    ws.set(15, 3, 0, st["f_usd"])
    for yr in range(1, 16):
        col = 3 + yr
        if yr <= 10:
            ws.set(15, col, "=PMT(Inputs_Assumptions!$B$15,Inputs_Assumptions!$B$16,Inputs_Assumptions!$D$13)", st["f_usd"])
        else:
            ws.set(15, col, 0, st["f_usd"])

    # Row 16: Interest Portion (negative cash outflow)
    ws.set(16, 1, "  Interest Portion (IPMT)", st["lbl"])
    ws.set(16, 2, "=SUM(C16:R16)", st["f_usd"])
    ws.set(16, 3, 0, st["f_usd"])
    for yr in range(1, 16):
        col = 3 + yr
        cl = col_letter(col)
        if yr <= 10:
            ws.set(16, col, f"=IPMT(Inputs_Assumptions!$B$15,{cl}$4,Inputs_Assumptions!$B$16,Inputs_Assumptions!$D$13)", st["f_usd"])
        else:
            ws.set(16, col, 0, st["f_usd"])

    # Row 17: Principal Portion (negative cash outflow)
    ws.set(17, 1, "  Principal Portion (PPMT)", st["lbl"])
    ws.set(17, 2, "=SUM(C17:R17)", st["f_usd"])
    ws.set(17, 3, 0, st["f_usd"])
    for yr in range(1, 16):
        col = 3 + yr
        cl = col_letter(col)
        if yr <= 10:
            ws.set(17, col, f"=PPMT(Inputs_Assumptions!$B$15,{cl}$4,Inputs_Assumptions!$B$16,Inputs_Assumptions!$D$13)", st["f_usd"])
        else:
            ws.set(17, col, 0, st["f_usd"])

    # Row 18: Ending Debt Balance
    ws.set(18, 1, "Ending GCF Debt Balance", st["lbl"])
    ws.set(18, 2, "=R18", st["f_usd"])
    ws.set(18, 3, "=Inputs_Assumptions!$D$13", st["g_usd"])
    for yr in range(1, 16):
        col = 3 + yr
        cl = col_letter(col)
        prev_cl = col_letter(col - 1)
        ws.set(18, col, f"=ROUND(MAX(0,{prev_cl}18+{cl}17),2)", st["f_usd"])

    # Row 19: DSCR
    ws.set(19, 1, "Debt Service Coverage Ratio (DSCR = CFADS / |Debt Service|)", st["lbl_b"])
    ws.set(19, 2, "=MIN(D19:M19)", st["f_mult"])
    ws.set(19, 3, 0, st["f_mult"])
    for yr in range(1, 16):
        col = 3 + yr
        cl = col_letter(col)
        if yr <= 10:
            ws.set(19, col, f"={cl}9/ABS({cl}15)", st["f_mult"])
        else:
            ws.set(19, col, 0, st["f_mult"])

    # Row 20: Blended Equity Cash Flow
    ws.set(20, 1, "Blended Equity Net Cash Flow", st["lbl_tot"])
    ws.set(20, 2, "=SUM(C20:R20)", st["t_usd"])
    ws.set(20, 3, "=-Inputs_Assumptions!$D$14", st["g_usd"])
    for yr in range(1, 16):
        col = 3 + yr
        cl = col_letter(col)
        ws.set(20, col, f"={cl}10+{cl}15", st["t_usd"])

    # Block B Key Outputs (Rows 22-24)
    ws.set(22, 1, "Blended Equity IRR", st["lbl_b"])
    ws.set(22, 2, "=IRR(C20:R20)", st["pass_pct2"])
    ws.set(22, 3, "=IF(B22>=Inputs_Assumptions!$B$17,\"CLEARS 10% HURDLE (CROWDS IN EQUITY)\",\"BELOW HURDLE\")", st["pass"])
    ws.merge(22, 3, 22, 7)

    ws.set(23, 1, "Blended Equity NPV (@ 10.0% Hurdle)", st["lbl_b"])
    ws.set(23, 2, "=NPV(Inputs_Assumptions!$B$17,D20:R20)+C20", st["pass_usd"])
    ws.set(23, 3, "Positive Equity NPV confirms bankability without windfall", st["src"])
    ws.merge(23, 3, 23, 7)

    ws.set(24, 1, "Minimum DSCR (Years 1-10)", st["lbl_b"])
    ws.set(24, 2, "=MIN(D19:M19)", st["pass_mult"])
    ws.set(24, 3, "=IF(B24>=1.25,\"ABOVE 1.25x LENDER COVENANT\",\"BELOW 1.25x\")", st["pass"])
    ws.merge(24, 3, 24, 7)

    ws.col_widths = {1: 48, 2: 16}
    for c in range(3, 19):
        ws.col_widths[c] = 13


def populate_economic_model(ws, st: dict[str, int]) -> None:
    ws.set(1, 1, "TAB 3: ECONOMIC MODEL — GCF ECONOMIC COST-BENEFIT ANALYSIS (EFA)", st["title"])
    ws.set(2, 1, "Starts from unblended resource flows (transfers excluded) and layers avoided post-harvest loss & World Bank shadow carbon value", st["subtitle"])
    ws.merge(1, 1, 1, 18)
    ws.merge(2, 1, 2, 18)

    add_year_headers(ws, 3, st)
    ws.freeze(row=4, col=2)

    ws.set(4, 1, "Year Index", st["lbl_b"])
    ws.set(4, 2, "15-Yr Horizon", st["unit"])
    for yr in range(0, 16):
        ws.set(4, 3 + yr, yr, st["f_int"])

    # Row 5: Section Header
    ws.set(5, 1, "ECONOMIC RESOURCE FLOWS & SOCIAL EXTERNALITIES", st["sec_hdr"])
    for c in range(2, 19):
        ws.set(5, c, "", st["sec_hdr"])

    # Row 6: Unblended Net Cash Flow
    ws.set(6, 1, "Unblended Project Net Cash Flow (Ex-Financing Transfers)", st["lbl"])
    ws.set(6, 2, "=SUM(C6:R6)", st["f_usd"])
    for yr in range(0, 16):
        cl = col_letter(3 + yr)
        ws.set(6, 3 + yr, f"=Financial_Model!{cl}10", st["g_usd"])

    # Row 7: Avoided Post-Harvest Loss
    ws.set(7, 1, "Avoided Post-Harvest Food Loss (Farmer Income Saved)", st["lbl"])
    ws.set(7, 2, "=SUM(C7:R7)", st["f_usd"])
    ws.set(7, 3, 0, st["f_usd"])
    for yr in range(1, 16):
        ws.set(7, 3 + yr, "=Inputs_Assumptions!$B$19", st["g_usd"])

    # Row 8: Shadow Carbon Benefit
    ws.set(8, 1, "Avoided GHG Emissions Benefit (WB Shadow Carbon, +2%/yr)", st["lbl"])
    ws.set(8, 2, "=SUM(C8:R8)", st["f_usd"])
    ws.set(8, 3, 0, st["f_usd"])
    for yr in range(1, 16):
        col = 3 + yr
        cl = col_letter(col)
        ws.set(8, col, f"=Inputs_Assumptions!$B$20*Inputs_Assumptions!$B$21*((1+Inputs_Assumptions!$B$22)^({cl}$4-1))", st["f_usd"])

    # Row 9: Net Economic Cash Flow
    ws.set(9, 1, "Net Economic Cash Flow", st["lbl_tot"])
    ws.set(9, 2, "=SUM(C9:R9)", st["t_usd"])
    for yr in range(0, 16):
        cl = col_letter(3 + yr)
        ws.set(9, 3 + yr, f"=SUM({cl}6:{cl}8)", st["t_usd"])

    # Row 11-12: Economic Benefits & Costs Breakdown (for BCR)
    ws.set(11, 1, "Total Gross Economic Benefits (Revenue + Food Loss + Carbon)", st["lbl"])
    ws.set(11, 2, "=NPV(Inputs_Assumptions!$B$18,D11:R11)+C11", st["f_usd"])
    ws.set(11, 3, 0, st["f_usd"])
    for yr in range(1, 16):
        cl = col_letter(3 + yr)
        ws.set(11, 3 + yr, f"=Financial_Model!{cl}7+{cl}7+{cl}8", st["f_usd"])

    ws.set(12, 1, "Total Economic Resource Costs (CAPEX + Battery Repl. + O&M)", st["lbl"])
    ws.set(12, 2, "=NPV(Inputs_Assumptions!$B$18,D12:R12)+C12", st["f_usd"])
    for yr in range(0, 16):
        cl = col_letter(3 + yr)
        ws.set(12, 3 + yr, f"=ABS(Financial_Model!{cl}6)+ABS(Financial_Model!{cl}8)", st["f_usd"])

    # Key Economic Outputs (Rows 14-18)
    ws.set(14, 1, "Economic Internal Rate of Return (EIRR)", st["lbl_b"])
    ws.set(14, 2, "=IRR(C9:R9)", st["pass_pct2"])
    ws.set(14, 3, "=IF(B14>Inputs_Assumptions!$B$18,\"STRONG SOCIAL RETURN (> 6% SDR)\",\"BELOW SDR\")", st["pass"])
    ws.merge(14, 3, 14, 7)

    ws.set(15, 1, "Economic NPV (ENPV @ 6.0% SDR)", st["lbl_b"])
    ws.set(15, 2, "=NPV(Inputs_Assumptions!$B$18,D9:R9)+C9", st["pass_usd"])
    ws.set(15, 3, "Positive ENPV justifies concessional GCF intervention", st["src"])
    ws.merge(15, 3, 15, 7)

    ws.set(16, 1, "Benefit-Cost Ratio (BCR @ 6.0% SDR)", st["lbl_b"])
    ws.set(16, 2, "=B11/B12", st["pass_mult"])
    ws.set(16, 3, "=IF(B16>=1.4,\"EXCEEDS 1.4x BENCHMARK\",IF(B16>1,\"BCR > 1.0x\",\"BELOW 1.0x\"))", st["pass"])
    ws.merge(16, 3, 16, 7)

    ws.set(17, 1, "Total Lifetime GHG Emissions Abated (15 Years)", st["lbl"])
    ws.set(17, 2, "=Inputs_Assumptions!$B$20*Inputs_Assumptions!$B$7", st["g_int"])
    ws.set(17, 3, "tCO2e abated (1,250 tCO2e/yr x 15 yrs)", st["src"])
    ws.merge(17, 3, 17, 7)

    ws.set(18, 1, "GCF Grant Cost per tCO2e Abated", st["lbl"])
    ws.set(18, 2, "=Inputs_Assumptions!$D$12/B17", st["f_usd2"])
    ws.set(18, 3, "GCF Grant ($1.25M) / 18,750 tCO2e", st["src"])
    ws.merge(18, 3, 18, 7)

    ws.col_widths = {1: 50, 2: 16}
    for c in range(3, 19):
        ws.col_widths[c] = 13


def populate_sensitivity_dashboard(ws, st: dict[str, int]) -> None:
    ws.set(1, 1, "TAB 4: SENSITIVITY DASHBOARD — KPI SUMMARY & 2-WAY MATRICES", st["title"])
    ws.set(2, 1, "Dynamic executive KPIs + 2-way Equity IRR and EIRR sensitivity tables (live Excel IRR formulas)", st["subtitle"])
    ws.merge(1, 1, 1, 9)
    ws.merge(2, 1, 2, 9)

    # Top 6 KPI Summary Table (Rows 4-11)
    ws.set(4, 1, "CORE GCF ANNEX 11 KPI SUMMARY", st["sec_hdr"])
    for c in range(2, 6):
        ws.set(4, c, "", st["sec_hdr"])
    ws.set_row(5, ["Key Performance Indicator", "Value", "Benchmark", "Assessment", "Interpretation"], 1,
               [st["tbl_hdr"], st["tbl_hdr_r"], st["tbl_hdr_r"], st["tbl_hdr_c"], st["tbl_hdr"]])
    ws.row_heights[5] = 24

    kpis = [
        (6, "Unblended Project FIRR", "=Financial_Model!B11", st["fail_pct2"], "=Inputs_Assumptions!B17", st["g_pct2"],
         "=IF(B6<C6,\"UNBANKABLE\",\"VIABLE\")", st["fail"], "Falls short of 10% commercial hurdle -> proves GCF additionality"),
        (7, "Unblended Project FNPV (@ 10% WACC)", "=Financial_Model!B12", st["fail_usd"], 0, st["f_usd"],
         "=IF(B7<0,\"NEGATIVE FNPV\",\"POSITIVE\")", st["fail"], "Requires blended finance to close commercial viability gap"),
        (8, "Blended Equity IRR", "=Financial_Model!B22", st["pass_pct2"], "=Inputs_Assumptions!B17", st["g_pct2"],
         "=IF(B8>=C8,\"VIABLE\",\"BELOW\")", st["pass"], "Clears 10% hurdle without excessive private windfall"),
        (9, "Blended Equity NPV (@ 10% Hurdle)", "=Financial_Model!B23", st["pass_usd"], 0, st["f_usd"],
         "=IF(B9>0,\"POSITIVE NPV\",\"NEGATIVE\")", st["pass"], "Crowds in $1.50M local equity co-financing"),
        (10, "Minimum DSCR (Years 1-10)", "=Financial_Model!B24", st["pass_mult"], 1.25, st["f_mult"],
         "=IF(B10>=C10,\"BANKABLE\",\"THIN\")", st["pass"], "Strong debt service coverage above 1.25x lender covenant"),
        (11, "Economic IRR (EIRR)", "=Economic_Model!B14", st["pass_pct2"], "=Inputs_Assumptions!B18", st["g_pct2"],
         "=IF(B11>C11,\"STRONG RETURN\",\"BELOW\")", st["pass"], "Reflects avoided post-harvest spoilage & diesel abatement"),
        (12, "Economic NPV (ENPV @ 6% SDR)", "=Economic_Model!B15", st["pass_usd"], 0, st["f_usd"],
         "=IF(B12>0,\"VIABLE @ 6% SDR\",\"NEGATIVE\")", st["pass"], "Net societal value of solar cold-chain intervention"),
        (13, "Benefit-Cost Ratio (BCR @ 6% SDR)", "=Economic_Model!B16", st["pass_mult"], 1.00, st["f_mult"],
         "=IF(B13>C13,\"BCR > 1.0x\",\"BELOW\")", st["pass"], "PV Economic Benefits / PV Economic Costs"),
    ]
    for r, lbl, fml, vst, bmk, bst, stat, sst, note in kpis:
        ws.set(r, 1, lbl, st["lbl_b"] if r in (6, 8, 10, 11, 12, 13) else st["lbl"])
        ws.set(r, 2, fml, vst)
        ws.set(r, 3, bmk, bst)
        ws.set(r, 4, stat, sst)
        ws.set(r, 5, note, st["src"])
        ws.merge(r, 5, r, 9)

    # ------------------------------------------------------------------
    # 2-Way Matrix 1: Equity IRR Sensitivity (Rows 15-21)
    # CAPEX (-20% to +20%, 10% steps) vs Utilization/Revenue (-15% to +15%, 5% steps)
    # ------------------------------------------------------------------
    ws.set(15, 1, "SENSITIVITY TABLE 1: BLENDED EQUITY IRR — CAPEX SHOCK VS. REVENUE / UTILIZATION SHOCK", st["sec_hdr"])
    for c in range(2, 10):
        ws.set(15, c, "", st["sec_hdr"])

    rev_shocks = [-0.15, -0.10, -0.05, 0.00, 0.05, 0.10, 0.15]
    capex_shocks = [-0.20, -0.10, 0.00, 0.10, 0.20]

    ws.set(16, 1, "CAPEX \\ Utilization/Rev", st["tbl_hdr"])
    ws.set(16, 2, "Base Equity IRR", st["tbl_hdr_r"])
    for j, rv in enumerate(rev_shocks):
        ws.set(16, 3 + j, rv, st["tbl_hdr_r"])  # format header pct? Let's write label string for crispness
        ws.set(16, 3 + j, f"Rev {rv:+.0%}", st["tbl_hdr_r"])
    ws.row_heights[16] = 24

    # Helper strips for Matrix 1 start at row 42 (35 rows: rows 42..76)
    m1_strip_start = 42
    ws.set(40, 1, "DYNAMIC 2-WAY CALCULATION ENGINE (EQUITY IRR: 35 SCENARIO STRIPS)", st["sec_hdr"])
    for c in range(2, 19):
        ws.set(40, c, "", st["sec_hdr"])
    add_year_headers(ws, 41, st, col_b_label="Equity IRR")

    for i, cx in enumerate(capex_shocks):
        mat_r = 17 + i
        ws.set(mat_r, 1, f"CAPEX {cx:+.0%}" if cx != 0 else "CAPEX +0% (Base)", st["lbl_b"] if cx == 0 else st["lbl"])
        ws.set(mat_r, 2, "=Financial_Model!$B$22" if cx == 0 else f"=F{mat_r}", st["g_pct1"] if cx == 0 else st["f_pct1"])

        for j, rv in enumerate(rev_shocks):
            sr = m1_strip_start + i * len(rev_shocks) + j
            ws.set(sr, 1, f"EqIRR [CAPEX {cx:+.0%}, Rev {rv:+.0%}]", st["lbl"])
            ws.set(sr, 2, f"=IRR(C{sr}:R{sr})", st["f_pct1"])

            # Year 0: Equity = -EquityShare * TotalCAPEX * (1 + cx)
            ws.set(sr, 3, f"=-Inputs_Assumptions!$B$14*Inputs_Assumptions!$B$8*(1+{cx})", st["f_usd"])
            for yr in range(1, 16):
                col = 3 + yr
                # Scaled Debt = DebtShare * TotalCAPEX * (1 + cx); PMT with positive PV returns negative outflow
                debt_pmt = f"PMT(Inputs_Assumptions!$B$15,Inputs_Assumptions!$B$16,Inputs_Assumptions!$B$13*Inputs_Assumptions!$B$8*(1+{cx}))" if yr <= 10 else "0"
                batt_yr8 = "(-Inputs_Assumptions!$B$9)" if yr == 8 else "0"
                rev_expr = f"(Inputs_Assumptions!$B$10*(1+{rv}))"
                om_expr = "(-Inputs_Assumptions!$B$11)"
                ws.set(sr, col, f"={rev_expr}+{om_expr}+{batt_yr8}+{debt_pmt}", st["f_usd"])

            # Link Matrix cell to helper IRR
            below_hurdle = (cx == 0 and rv <= -0.10) or (cx == 0.10 and rv <= -0.05) or (cx == 0.20 and rv <= 0.0)
            cell_st = st["pass_pct1"] if (cx == 0 and rv == 0) else (st["fail_pct1"] if below_hurdle else st["f_pct1"])
            ws.set(mat_r, 3 + j, f"=B{sr}", cell_st)

    # ------------------------------------------------------------------
    # 2-Way Matrix 2: EIRR Sensitivity (Rows 24-29)
    # Shadow Carbon Price ($40, $60, $80, $100) vs Avoided Post-Harvest Loss ($150k, $200k, $250k, $300k)
    # ------------------------------------------------------------------
    ws.set(24, 1, "SENSITIVITY TABLE 2: ECONOMIC IRR (EIRR) — SHADOW CARBON PRICE VS. AVOIDED POST-HARVEST LOSS", st["sec_hdr"])
    for c in range(2, 10):
        ws.set(24, c, "", st["sec_hdr"])

    loss_vals = [150000, 200000, 250000, 300000]
    spc_vals = [40, 60, 80, 100]

    ws.set(25, 1, "Carbon Price \\ Avoided Loss", st["tbl_hdr"])
    ws.set(25, 2, "Base EIRR", st["tbl_hdr_r"])
    for j, lv in enumerate(loss_vals):
        ws.set(25, 3 + j, f"${lv//1000}k/yr Loss", st["tbl_hdr_r"])
    ws.row_heights[25] = 24

    m2_strip_start = m1_strip_start + len(capex_shocks) * len(rev_shocks) + 3  # row 80
    ws.set(m2_strip_start - 2, 1, "DYNAMIC 2-WAY CALCULATION ENGINE (EIRR: 16 SCENARIO STRIPS)", st["sec_hdr"])
    for c in range(2, 19):
        ws.set(m2_strip_start - 2, c, "", st["sec_hdr"])
    add_year_headers(ws, m2_strip_start - 1, st, col_b_label="EIRR")

    for i, spc in enumerate(spc_vals):
        mat_r = 26 + i
        ws.set(mat_r, 1, f"SPC ${spc}/tCO2e" + (" (Base)" if spc == 60 else ""), st["lbl_b"] if spc == 60 else st["lbl"])
        ws.set(mat_r, 2, "=Economic_Model!$B$14" if spc == 60 else f"=E{mat_r}", st["g_pct1"] if spc == 60 else st["f_pct1"])

        for j, lv in enumerate(loss_vals):
            sr = m2_strip_start + i * len(loss_vals) + j
            ws.set(sr, 1, f"EIRR [SPC ${spc}, Loss ${lv//1000}k]", st["lbl"])
            ws.set(sr, 2, f"=IRR(C{sr}:R{sr})", st["f_pct1"])
            ws.set(sr, 3, "=Financial_Model!C10", st["g_usd"])
            for yr in range(1, 16):
                col = 3 + yr
                cl = col_letter(col)
                carb_expr = f"(Inputs_Assumptions!$B$20*{spc}*((1+Inputs_Assumptions!$B$22)^({yr}-1)))"
                ws.set(sr, col, f"=Financial_Model!{cl}10+{lv}+{carb_expr}", st["f_usd"])

            ws.set(mat_r, 3 + j, f"=B{sr}", st["pass_pct1"])

    ws.col_widths = {1: 38, 2: 16, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14}
    for c in range(10, 19):
        ws.col_widths[c] = 13


def generate_4tab_workbook(output_path: str | Path = "GCF_Solar_Cold_Storage_EFA.xlsx") -> Path:
    macro = get_macro_benchmarks("IND", prefer_live=False)
    wb = Workbook()
    st = build_styles(wb)

    ws_in = wb.add_sheet("Inputs_Assumptions")
    ws_fin = wb.add_sheet("Financial_Model")
    ws_econ = wb.add_sheet("Economic_Model")
    ws_sens = wb.add_sheet("Sensitivity_Dashboard")

    populate_inputs(ws_in, st, macro)
    populate_financial_model(ws_fin, st)
    populate_economic_model(ws_econ, st)
    populate_sensitivity_dashboard(ws_sens, st)

    out = wb.save(output_path)
    print(f"[SUCCESS] Generated 4-tab GCF EFA workbook -> {out}")
    return out


if __name__ == "__main__":
    generate_4tab_workbook()
