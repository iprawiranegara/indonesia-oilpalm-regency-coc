#!/usr/bin/env python3
"""Build and LibreOffice-verify the 8-sheet live-formula Excel deliverable:
  outputs/Indonesia_OilPalm_Regency_COC_v1.xlsx

Usage:
  python scripts/build_coc_workbook.py [--soffice /usr/bin/soffice]

Design conventions:
  - Every derived number across Parameters_and_Allocation, Summary_National_Provinces,
    Kabupaten_514_Master, Products_National_4Tracks, Kabupaten_11Products_Econ,
    MultiYear_Yields_2016_2025, and Checks is a live Excel formula.
  - Blue font = verified inputs; black font = live same-sheet formulas; green font = cross-sheet links.
  - Exact IPCC (2006 / 2019 / 2013 Wetlands) carbon-pool labels throughout:
      Biomass + DOM + mineral SOC  |  Drained organic soil (peat)  |  Total COC
  - Delivered workbook is the headless LibreOffice-recalculated file (populated formula caches,
    verified for 0 error cells, 0 missing caches, 27/27 Checks TRUE, full district-product CSV parity,
    and dynamic AnP/OER/LHV perturbation response).
"""
from __future__ import annotations

import argparse
import csv
import json
import math
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.pagebreak import Break
import yaml

ROOT = Path(__file__).resolve().parents[1]
CFG_PATH = ROOT / "config" / "parameters.yaml"
DATA_DIR = ROOT / "data" / "processed"
OUT_DIR = ROOT / "outputs"
DELIVERABLE_XLSX = OUT_DIR / "Indonesia_OilPalm_Regency_COC_v1.xlsx"

# Visual palette (clean restrained research palette)
NAVY = "1B365D"
SLATE = "2F5597"
SUBHDR = "D9E1F2"
ZEBRA = "F7F9FC"
TOTAL_BG = "E8EEF5"
PASS_BG = "E2EFDA"
WARN_BG = "FFF2CC"
BORDER_CLR = "BFBFBF"

THIN = Side(style="thin", color=BORDER_CLR)
MED_NAVY = Side(style="medium", color=NAVY)
DOUBLE_BOT = Side(style="double", color=NAVY)

BDR_CELL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
BDR_HDR = Border(left=THIN, right=THIN, top=MED_NAVY, bottom=MED_NAVY)
BDR_TOT = Border(left=THIN, right=THIN, top=THIN, bottom=DOUBLE_BOT)

F_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="1B365D")
F_SEC = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
F_HDR = Font(name="Calibri", size=10, bold=True, color="1B365D")
F_INPUT = Font(name="Calibri", size=10, color="0000FF")       # Blue = verified input
F_FORMULA = Font(name="Calibri", size=10, color="000000")     # Black = live formula
F_LINK = Font(name="Calibri", size=10, color="006100")        # Green = cross-sheet link
F_TEXT = Font(name="Calibri", size=10, color="1F1F1F")
F_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
F_BOLD_LINK = Font(name="Calibri", size=10, bold=True, color="006100")
F_NOTE = Font(name="Calibri", size=9, italic=True, color="404040")

FILL_TITLE = PatternFill("solid", fgColor=NAVY)
FILL_SEC = PatternFill("solid", fgColor=SLATE)
FILL_HDR = PatternFill("solid", fgColor=SUBHDR)
FILL_ZEBRA = PatternFill("solid", fgColor=ZEBRA)
FILL_TOT = PatternFill("solid", fgColor=TOTAL_BG)
FILL_PASS = PatternFill("solid", fgColor=PASS_BG)

AL_LEFT = Alignment(horizontal="left", vertical="center", indent=1)
AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
AL_RIGHT = Alignment(horizontal="right", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center")
AL_HDR = Alignment(horizontal="center", vertical="center", wrap_text=True)

FMT_INT = "#,##0"
FMT_DEC1 = "#,##0.0"
FMT_DEC2 = "#,##0.00"
FMT_DEC3 = "#,##0.000"
FMT_DEC4 = "#,##0.0000"
FMT_DEC6 = "0.000000"
FMT_PCT = "0.0%"
FMT_PCT2 = "0.00%"
FMT_USD = "$#,##0.00"


def style_banner(ws: Any, row: int, max_col: int, text: str, is_title: bool = False) -> None:
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_TITLE if is_title else F_SEC
    c.fill = FILL_TITLE if is_title else FILL_SEC
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row].height = 28 if is_title else 22


def configure_print(ws: Any, landscape: bool = True, title_rows: str | None = None, fit_w: int = 1, fit_h: int = 0, title_cols: str | None = None) -> None:
    ws.views.sheetView[0].showGridLines = True
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if landscape else ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = fit_h
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    if title_rows:
        ws.print_title_rows = title_rows
    if title_cols:
        ws.print_title_cols = title_cols


def set_col_widths(ws: Any, widths: dict[int, float]) -> None:
    for col_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def parse_opt_float(val: str) -> float | None:
    if val in (None, ""):
        return None
    return float(val)


def build_workbook(raw_path: Path) -> None:
    with open(CFG_PATH) as f:
        cfg = yaml.safe_load(f)
    with open(OUT_DIR / "indonesia_kabupaten_514_coc_master.csv") as f:
        master_rows = list(csv.DictReader(f))
    with open(OUT_DIR / "indonesia_province_38_national_coc_summary.csv") as f:
        prov_summary_csv = list(csv.DictReader(f))
    with open(DATA_DIR / "bps_ditjenbun_2016_2025_provinces.csv") as f:
        panel_rows = list(csv.DictReader(f))
    with open(OUT_DIR / "national_coc_reconciliation_audit.json") as f:
        audit_json = json.load(f)

    assert len(master_rows) == 514
    provs_38 = [r for r in prov_summary_csv if r["province_geocode"] != "00"]
    assert len(provs_38) == 38

    wb = openpyxl.Workbook()
    wb.properties.creator = "Izzu Prawiranegara"
    wb.properties.lastModifiedBy = "Izzu Prawiranegara"
    wb.properties.title = "Indonesian Regency-Level Oil Palm Carbon Opportunity Cost (COC) Dataset v1.0"
    wb.properties.subject = "Subnational Carbon Opportunity Cost (COC) accounting for Indonesian palm oil"
    wb.properties.description = "514 Indonesian kabupatens/kotas (38 provinces), 11 palm-chain products, 4 co-product allocation tracks, 2020-2024 5-year ATAP moving average."
    wb.properties.keywords = "carbon opportunity cost, oil palm, Indonesia, GHG Protocol, LSRG, PACT, IPCC, peatland"
    if wb.active is not None:
        wb.remove(wb.active)

    # =========================================================================
    # SHEET 1: README_Metadata
    # =========================================================================
    ws_readme = wb.create_sheet("README_Metadata")
    style_banner(ws_readme, 1, 5, "Indonesian Regency-Level Oil Palm Carbon Opportunity Cost (COC) Dataset — v1.0", is_title=True)
    ws_readme.merge_cells("A2:E2")
    c2 = ws_readme["A2"]
    c2.value = "514 Official BPS/BIG Kabupatens/Kotas (38 Provinces)  |  11 Palm-Chain Products  |  4 Allocation Tracks  |  2020–2024 5-Year Moving-Average Baseline"
    c2.font = F_SUBTITLE
    c2.alignment = AL_LEFT
    ws_readme.row_dimensions[2].height = 20

    meta_rows = [
        ("SECTION", "1. Scope, Governing Standards, and Methodological Specifications"),
        ("Primary COC method", "Track B — GHG Protocol Land Sector and Removals Guidance (LSRG v1.0, 2026) Chapter 8 Eq. 8.3–8.4 linear annualization over AnP = 25 years (commercial oil palm replanting lifespan; IPCC 2019 Vol. 4 Ch. 5 Table 5.3; LSRG Ch. 7–8), MoEF (2022) 2nd FREL island-specific primary-forest native carbon stocks (AGB + BGB + DOM), matched full-pool crop stock C_prod = 60.0 t C/ha, empirical mineral SOC proxy = 20.8 t C/ha on mineral-soil fraction (1 - f_peat), plus ongoing annual drained organic soil (peat) oxidation weighted by f_peat."),
        ("International benchmark", "Track A — Searchinger et al. (2018), Nature 564:249–253 (EDfig3 native vegetation carbon & EDfig4 top-1 m soil carbon; exact 100-year tropical-forest release schedules from MOESM2 Sheets 5 & 5c discounted over t = 0..99 at 4%, with -25% mineral SOC loss restricted to mineral fraction 1 - f_peat, plus recurring annual drained organic soil oxidation)."),
        ("Exact IPCC carbon-pool labels", "Per IPCC (2006 / 2019) Vol. 4 Ch. 1 Table 1.1 & Ch. 2 Eq. 2.24–2.26 and IPCC (2013 Wetlands Supplement) Ch. 2: Pool 1 = 'Biomass + DOM + mineral SOC' (annualized over 25 yr); Pool 2 = 'Drained organic soil (peat)' (recurring annual CO2+DOC oxidation flux, never divided by 25 yr); Sum = 'Total COC'. Drained oil palm on peat falls under IPCC land-use category Cropland (perennial) on drained inland organic soils."),
        ("Primary yield window", "2020–2024 5-year post-reconciliation ATAP moving average (area-weighted pooled ratio ∑FFB/∑area = 14.422 t FFB/ha/yr; simple 5-year annual mean = 14.439 t FFB/ha/yr), temporally aligned with 2020–2024 BPS FOB prices, 2020–2024 export-verified PKS volumes, and The TreeMap (2026) 10 m extent. Parallel columns report 2022–2024 3-year and 2024 single-year ATAP comparators. District yields are statistical estimates (3-census smallholder scaling + single-year satellite estate disaggregation)."),
        ("Primary area denominator", "TM + TBM (mature plus rotational immature area; excludes damaged/non-productive TTM/TR). Three zero-CPO districts retain 35.74 ha of TM+TBM (Majene, Gowa, Kota Kendari); per-ha and yield denominators in Summary_National_Provinces restrict to the 253 producing districts (14,711,840.3 ha) while total area columns reconcile to the full 514-district BPS total (14,711,876.0 ha). Parallel comparators report TM-only and TM + TBM + TR."),
        ("Co-product standards & tracks", "GHG Protocol LSRS v1.1 (2026) §6.3 / LSRG v1.0 Ch. 8, ISO 14044/14067, and WBCSD PACT Methodology v3.0 (2025) §3.3.1.4 (RSPO PalmGHG excluded). Four parallel tracks: (1) Economic (recommended primary; PACT total-value ratio >5:1 at all 4 boundaries), (2) Hybrid (Economic at Mill/KCP & Refineries -> Energy LHV at Transesterification), (3) Full-Chain Energy (LHV), and (4) Full-Chain Mass."),
        ("Mill boiler self-use & exiting PKS", "100% of mesocarp fibre (~120 kg/t FFB) and boiler-burned PKS stay inside the mill boundary (0 allocated COC). Exiting PKS = 0.020504 t/t FFB (export-floor baseline: 2020–2024 BPS HS 14049091 exports 21,751,144 t / Ditjenbun CPO 230,203,494 t × 0.217 OER; fixed per t FFB under OER sensitivity, with 50 kg/t FFB technical surplus documented in METHODOLOGY.md)."),
        ("SECTION", "2. Workbook Color & Audit Conventions"),
        ("Blue font", "Verified external input data (statistical figures, spatial overlay metrics, literature emission factors, BPS FOB prices, LHVs)."),
        ("Black font", "Live same-sheet Excel formulas."),
        ("Green font", "Live cross-sheet formula links (e.g., referencing Parameters_and_Allocation or Kabupaten_514_Master)."),
        ("Checks sheet gate", "All quantitative reconciliations, conservation checks (Gate 1–3 = 1.000000 across all 4 tracks), single-source parameter links (OER B30=C15, FAME LHV D41=C16), pool additivity checks, and national total checks are enforced via live boolean formulas on the Checks sheet (27/27 must evaluate to TRUE)."),
        ("SECTION", "3. Sheet Directory"),
        ("README_Metadata", "Scope, governing standards, IPCC pool definitions, color conventions, and external bibliography."),
        ("Parameters_and_Allocation", "Central live-formula input & parameter registry: accounting horizons, MoEF FREL 2022 stocks, peat oxidation rates, mass balances (with B30=C15 OER and D41=C16 FAME LHV single-source links), matched-window 8-digit BPS FOB prices, LHVs, PACT value ratios, and all 44 chained co-product multipliers."),
        ("Summary_National_Provinces", "100% live-formula summary across all 38 provinces plus INDONESIA (TOTAL) via SUMIFS over Kabupaten_514_Master: areas, production, peat share, yields, LU_COC (Mt CO2e/yr), per-ha, per-t FFB, per-t CPO (4 tracks), and per-MJ FAME."),
        ("Kabupaten_514_Master", "All 514 official BPS/BIG kabupatens/kotas (253 oil-palm producing, 261 non-producing) with 1:1 GADM 4.1 crosswalk & match status (497 unique GID_2, 17 unmatched post-GADM-4.1 splits), 5-yr areas & yields, 10 m The TreeMap (2026) x GFW peat overlay, and live-formula Track B (primary) & Track A (benchmark) COC factors."),
        ("Products_National_4Tracks", "Indonesia national production-weighted COC across all 11 palm-chain products × 4 allocation tracks (44 live-formula rows) with pool decomposition and Searchinger et al. (2018) global benchmarks."),
        ("Kabupaten_11Products_Econ", "All 253 producing kabupatens × all 11 products under the Primary Economic allocation track (Track B 25-yr primary, live formulas) plus FAME biodiesel intensity (g CO2e/MJ)."),
        ("MultiYear_Yields_2016_2025", "10-year (2016–2025) official final (ATAP) national & provincial oil palm series (ALL, PBN, PBS, PR) plus 2025 official FFB production and live implied OER verification (0.21482 vs 0.217 default)."),
        ("Checks", "27 live boolean verification assertions covering conservation, national reconciliation, single-source parameter links, cross-sheet parity, and pool additivity."),
        ("SECTION", "4. External Data Sources & Publications"),
        ("GHG Protocol (2026a, 2026b)", "Land Sector and Removals Guidance v1.0 & Standard v1.1 (published 30 June 2026). World Resources Institute & WBCSD. https://ghgprotocol.org/land-sector-and-removals-initiative"),
        ("Searchinger et al. (2018)", "Assessing the efficiency of changes in land use for mitigating climate change. Nature, 564, 249–253. https://doi.org/10.1038/s41586-018-0757-z"),
        ("IPCC (2014, 2019)", "2013 Supplement to the 2006 IPCC Guidelines: Wetlands (Ch. 2 Tables 2.1–2.2); 2019 Refinement Vol. 4 AFOLU (Ch. 1–2, Ch. 5 Tables 5.3 & 5.5). Geneva: IPCC."),
        ("WBCSD PACT (2025)", "PACT Methodology v3.0: Calculating and Exchanging Cradle-to-Gate Product Carbon Footprints (§3.3.1.4). Geneva: WBCSD. https://www.carbon-transparency.org/"),
        ("MoEF (2022)", "The Second Forest Reference Emission Level (FREL) for Deforestation and Forest Degradation (Appendix D). Jakarta: Ministry of Environment and Forestry, Republic of Indonesia."),
        ("The TreeMap (2026)", "Global oil palm expansion 2001–2024 (v1.1). Zenodo (CC BY-NC 4.0). https://doi.org/10.5281/zenodo.20747717"),
        ("BPS & Ditjenbun (2018–2026)", "BPS Statistik Kelapa Sawit Indonesia (2017–2023) & Statistik Tanaman Perkebunan Tahunan Indonesia 2025; Ditjenbun Statistik Perkebunan Unggulan Nasional (2020–2022, 2022–2024, 2024–2026 Jilid I Tables 1.15, 1.18, 1.19, 1.22, 1.25) & SK Dirjenbun 188/2026 (ATAP 2025)."),
        ("SEA Peat Subsidence Studies & van Straaten et al. (2015)", "Subsidence carbon-loss compilation (63.15 t CO2/ha/yr, 14 published estimates; no separate DOC added): DID & LAWOO (1996) & Maswar (2011) PhD thesis via Couwenberg & Hooijer (2013, Mires and Peat 12:1–13), Othman et al. (2011), Hooijer et al. (2012, Biogeosciences 9:1053–1071, Table 2). Mineral SOC proxy: van Straaten et al. (2015, PNAS 112:9956–9960; top-10 cm fraction applied to 0–30 cm stock)."),
        ("Edwards et al. (2019) & Waite et al. (2026)", "JRC115952 Biofuel Input Data v1d (https://doi.org/10.2760/69179); WRI Carbon Opportunity Cost Calculation Tool v1.0 (https://www.wri.org/research/carbon-opportunity-cost-calculation-tool)."),
    ]
    r_idx = 4
    for k, v in meta_rows:
        if k == "SECTION":
            if v.startswith("3."):
                ws_readme.row_breaks.append(Break(id=r_idx - 1))
            style_banner(ws_readme, r_idx, 5, v, is_title=False)
            r_idx += 1
            continue
        ws_readme.cell(row=r_idx, column=1, value=k).font = F_BOLD
        ws_readme.cell(row=r_idx, column=1).alignment = AL_LEFT_WRAP
        ws_readme.cell(row=r_idx, column=1).border = BDR_CELL
        ws_readme.cell(row=r_idx, column=1).fill = FILL_ZEBRA
        ws_readme.merge_cells(start_row=r_idx, start_column=2, end_row=r_idx, end_column=5)
        vc = ws_readme.cell(row=r_idx, column=2, value=v)
        vc.font = F_TEXT
        vc.alignment = AL_LEFT_WRAP
        for ci in range(2, 6):
            ws_readme.cell(row=r_idx, column=ci).border = BDR_CELL
        lines = max(1, math.ceil(len(v) / 118))
        ws_readme.row_dimensions[r_idx].height = max(18, lines * 13 + 5)
        r_idx += 1

    set_col_widths(ws_readme, {1: 30, 2: 34, 3: 34, 4: 34, 5: 34})
    configure_print(ws_readme, landscape=True, fit_w=1, fit_h=0)

    # =========================================================================
    # SHEET 2: Parameters_and_Allocation
    # =========================================================================
    ws_p = wb.create_sheet("Parameters_and_Allocation")
    P_NAME = "Parameters_and_Allocation"
    style_banner(ws_p, 1, 9, "Verified Parameters, MoEF FREL 2022 Reference Stocks, and 4-Track Co-Product Allocation Engine", is_title=True)

    # Section A: Core Land-Carbon & Processing Parameters (Rows 3-17)
    style_banner(ws_p, 3, 9, "A. Core Accounting Parameters (Blue = Verified Input; Black = Formula)", is_title=False)
    hdrs_a = ["Parameter", "Symbol", "Value", "Unit", "Scope / Role", "Authoritative Source", "", "", ""]
    ws_p.merge_cells("F4:I4")
    for ci, h in enumerate(hdrs_a[:6], 1):
        c = ws_p.cell(row=4, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    for ci in range(7, 10):
        ws_p.cell(row=4, column=ci).fill = FILL_HDR; ws_p.cell(row=4, column=ci).border = BDR_HDR
    ws_p.row_dimensions[4].height = 22

    # Exact fixed rows for downstream cross-sheet references!
    # Row 5: CO2_to_C (=44/12) -> C5
    # Row 6: AnP_primary (25) -> C6
    # Row 7: AnP_short (20) -> C7
    # Row 8: AnP_long (30) -> C8
    # Row 9: C_prod_full_pool (60.0) -> C9
    # Row 10: Mineral_SOC_loss_primary (20.8) -> C10
    # Row 11: Mineral_SOC_loss_IPCC_T1 (0.0) -> C11
    # Row 12: Peat_EF_IPCC (43.34) -> C12
    # Row 13: Peat_EF_Hooijer (63.15) -> C13
    # Row 14: Peat_EF_Searchinger_ref (55.0) -> C14
    # Row 15: OER (0.217) -> C15
    # Row 16: FAME_LHV (37.0) -> C16
    params_a = [
        ("CO2 to C molecular weight ratio", "44/12", "=44/12", "t CO2 / t C", "Exact stoichiometric factor", "IPCC (2006 / 2019) Vol. 4", FMT_DEC6, False),
        ("Primary linear annualization period", "AnP_base", 25, "years", "Primary (oil palm replanting cycle)", "IPCC (2019) Vol. 4 Ch. 5 Table 5.3; GHG Protocol LSRG Ch. 7–8", FMT_INT, True),
        ("Short annualization horizon (LCL)", "AnP_short", 20, "years", "Sensitivity (LSRG LCL default)", "GHG Protocol LSRG v1.0 Ch. 8; IPCC default transition", FMT_INT, True),
        ("Long annualization horizon", "AnP_long", 30, "years", "Sensitivity (WRI long option)", "Waite et al. (2026) WRI COC Calculation Tool v1.0", FMT_INT, True),
        ("Oil palm standing carbon stock (full pool)", "C_prod", 60.0, "t C / ha", "Matched AGB + BGB + DOM boundary", "Searchinger et al. (2018) MOESM2 Sheet 5 cell E179", FMT_DEC2, True),
        ("Empirical mineral SOC proxy (forest -> palm)", "dC_SOC_emp", 20.8, "t C / ha", "Primary mineral SOC proxy on (1 - f_peat)", "Extrapolated proxy: 40% loss (0.6±0.1 top-10 cm fraction, van Straaten et al. 2015) × 52 t C/ha LAC 0–30 cm (IPCC 2019 Table 2.3)", FMT_DEC2, True),
        ("Zero mineral SOC loss sensitivity", "dC_SOC_zero", 0.0, "t C / ha", "Sensitivity (no loss credit; F_LU=1.01)", "IPCC (2019) Vol. 4 Ch. 5 Table 5.5 (F_LU = 1.01 tropical wet perennial tree crop; treated as zero loss credit)", FMT_DEC2, True),
        ("Drained organic soil (peat) EF — IPCC Tier 1", "EF_peat_IPCC", 43.34, "t CO2 / ha / yr", "Primary ongoing annual flux (CO2 + DOC)", "IPCC (2014) 2013 Wetlands Suppl. Ch. 2 Table 2.1 (11.0) + Table 2.2 (0.82 t C/ha/yr) × 44/12", FMT_DEC2, True),
        ("Drained organic soil (peat) EF — SEA Subsidence", "EF_peat_SEA_sub", 63.15, "t CO2 / ha / yr", "High-oxidation comparator (no separate DOC added)", "Unweighted mean of 14 published SEA oil-palm peat subsidence estimates (17.2227 t C/ha/yr × 44/12): DID & LAWOO 1996, Maswar 2011 thesis, Othman 2011, Couwenberg & Hooijer 2013, Hooijer 2012 Table 2", FMT_DEC2, True),
        ("Drained organic soil (peat) EF — Searchinger ref", "EF_peat_S18", 55.0, "t CO2 / ha / yr", "Global literature midpoint reference", "Searchinger et al. (2018) Nature p. 6 (15 t C/ha/yr × 44/12)", FMT_DEC2, True),
        ("Crude Palm Oil extraction rate", "OER", 0.217, "t CPO / t FFB", "Primary FFB conversion (2025 BPS check: 0.21482)", "Indonesian national mill benchmark; verified within 1.0% of BPS 2025 ATAP official FFB/CPO", FMT_DEC4, True),
        ("FAME biodiesel lower heating value", "LHV_FAME", 37.0, "MJ / kg (GJ / t)", "Per-MJ biodiesel COC conversion", "EU RED II Annex III / Edwards et al. (2019) JRC115952 Table 217", FMT_DEC2, True),
    ]
    for offset, (pname, sym, val, unit, role, src, nfmt, is_inp) in enumerate(params_a):
        r = 5 + offset
        ws_p.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        vals = [pname, sym, val, unit, role, src]
        for ci, v in enumerate(vals, 1):
            cell = ws_p.cell(row=r, column=ci, value=v)
            cell.border = BDR_CELL
            if ci == 3:
                cell.font = F_INPUT if is_inp else F_FORMULA
                cell.number_format = nfmt
                cell.alignment = AL_RIGHT
            elif ci == 2:
                cell.font = F_BOLD; cell.alignment = AL_CENTER
            elif ci == 4:
                cell.font = F_TEXT; cell.alignment = AL_CENTER
            else:
                cell.font = F_TEXT; cell.alignment = AL_LEFT_WRAP
        for ci in range(7, 10):
            ws_p.cell(row=r, column=ci).border = BDR_CELL
        lines_a = max(1, math.ceil(len(role) / 28), math.ceil(len(src) / 68))
        ws_p.row_dimensions[r].height = max(18, lines_a * 13 + 4)

    # Section B: MoEF (2022) 2nd FREL Native Primary Forest Carbon Stocks (Rows 18-26)
    # Lookup table range: A20:C26 (Island | Primary Dryland | Primary Swamp)
    style_banner(ws_p, 18, 9, "B. MoEF (2022) Second FREL Island-Specific Primary Forest Carbon Stocks (AGB + BGB + DOM, t C / ha)", is_title=False)
    ws_p.merge_cells("D19:I19")
    for ci, h in enumerate(["Island Region (FREL)", "Primary Dryland (t C/ha)", "Primary Swamp (t C/ha)", "Source & Fallback Note"], 1):
        c = ws_p.cell(row=19, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    for ci in range(5, 10):
        ws_p.cell(row=19, column=ci).fill = FILL_HDR; ws_p.cell(row=19, column=ci).border = BDR_HDR
    ws_p.row_dimensions[19].height = 22

    frel_order = [
        ("Sumatra", "MoEF (2022) 2nd FREL Appendix D — Sumatra primary dryland & primary swamp forest"),
        ("Kalimantan", "MoEF (2022) 2nd FREL Appendix D — Kalimantan primary dryland & primary swamp forest"),
        ("Sulawesi", "MoEF (2022) 2nd FREL Appendix D — Sulawesi dryland; Indonesia avg primary swamp fallback (165.2249) if peat occurs"),
        ("Papua", "MoEF (2022) 2nd FREL Appendix D — Papua primary dryland & primary swamp forest"),
        ("Maluku", "MoEF (2022) 2nd FREL Appendix D — Maluku dryland; Indonesia avg primary swamp fallback"),
        ("Java", "MoEF (2022) 2nd FREL Appendix D — Java dryland; Indonesia avg primary swamp fallback"),
        ("Bali_Nusa_Tenggara", "MoEF (2022) 2nd FREL Appendix D — Bali & Nusa Tenggara dryland; Indonesia avg primary swamp fallback"),
    ]
    frel_cfg = cfg["track_b_lsrg_frel"]["moef_frel_2022_primary_tc_ha"]
    for idx_i, (isl, note) in enumerate(frel_order):
        r = 20 + idx_i
        ws_p.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        ws_p.cell(row=r, column=1, value=isl).font = F_BOLD
        ws_p.cell(row=r, column=1).alignment = AL_LEFT
        ws_p.cell(row=r, column=1).border = BDR_CELL
        for ci, key in [(2, "primary_dryland"), (3, "primary_swamp")]:
            c = ws_p.cell(row=r, column=ci, value=float(frel_cfg[isl][key]))
            c.font = F_INPUT; c.number_format = FMT_DEC4; c.alignment = AL_RIGHT; c.border = BDR_CELL
        nc = ws_p.cell(row=r, column=4, value=note)
        nc.font = F_TEXT; nc.alignment = AL_LEFT_WRAP; nc.border = BDR_CELL
        for ci in range(5, 10):
            ws_p.cell(row=r, column=ci).border = BDR_CELL
        ws_p.row_dimensions[r].height = max(18, math.ceil(len(note) / 92) * 13 + 4)

    # Explicit break after Section B (row 26) so Sections A+B stay together on Page 1 and C+D on Page 2
    ws_p.row_breaks.append(Break(id=26))

    # Section C: Stage-by-Stage Processing Mass Balances, BPS FOB Prices, LHVs & Live Allocation (Rows 28-46)
    style_banner(ws_p, 28, 9, "C. Processing Stage Inputs, Matched-Window 8-Digit BPS FOB Prices, LHVs & Live Stage Allocation Shares", is_title=False)
    hdrs_c = [
        "Stage / Product", "Mass Yield\n(t out / t in)", "Matched BPS FOB\nPrice (USD/t)", "LHV\n(MJ/kg)",
        "Econ Value\n(USD / t in)", "Econ Share\n(%)", "Energy Share\n(%)", "Mass Share\n(%)", "PACT Max/Min\nValue Ratio"
    ]
    for ci, h in enumerate(hdrs_c, 1):
        c = ws_p.cell(row=29, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    ws_p.row_dimensions[29].height = 28

    alloc = cfg["co_product_allocation"]
    m_cfg = alloc["mill_kcp_exiting_per_ffb"]
    ref_cfg = alloc["refining_mass_balance"]
    tr_cfg = alloc["transesterification_mass_balance"]
    lhv_cfg = alloc["lhv_mj_per_kg"]
    pr_cfg = alloc["bps_fob_prices_usd_per_t"]

    # Stage 1 rows: 30-33 (CPO, PKO, PKM, PKS) -> Total row 34
    #   NOTE: B30 links dynamically to =C15 (single-source OER); PKO/PKM/PKS remain fixed per t FFB.
    # Stage 2a rows: 35-36 (RBDPO, PFAD) -> Total row 37
    # Stage 2b rows: 38-39 (RBDPKO, PKFAD) -> Total row 40
    # Stage 3 rows: 41-42 (FAME, Crude_Glycerine) -> Total row 43
    #   NOTE: D41 links dynamically to =C16 (single-source FAME LHV).
    stages = [
        ("Stage 1: Mill + KCP (per 1.000 t FFB)", 30, [
            ("CPO", "=C15", pr_cfg["stage1_mill_kcp_2020_2024"]["cpo"], lhv_cfg["cpo"]),
            ("PKO", m_cfg["pko"], pr_cfg["stage1_mill_kcp_2020_2024"]["pko"], lhv_cfg["pko"]),
            ("PKM", m_cfg["pkm"], pr_cfg["stage1_mill_kcp_2020_2024"]["pkm"], lhv_cfg["pkm"]),
            ("PKS (exiting export floor)", m_cfg["pks_exiting_export_floor"], pr_cfg["stage1_mill_kcp_2020_2024"]["pks"], lhv_cfg["pks"]),
        ]),
        ("Stage 2a: CPO Refining (per 1.000 t CPO)", 35, [
            ("RBDPO", ref_cfg["rbdpo_per_cpo"], pr_cfg["stage2a_cpo_refining_2020_2022_2024"]["rbdpo"], lhv_cfg["rbdpo"]),
            ("PFAD", ref_cfg["pfad_per_cpo"], pr_cfg["stage2a_cpo_refining_2020_2022_2024"]["pfad"], lhv_cfg["pfad"]),
        ]),
        ("Stage 2b: PKO Refining (per 1.000 t PKO)", 38, [
            ("RBDPKO", ref_cfg["rbdpko_per_pko"], pr_cfg["stage2b_pko_refining_2020_2022_2024"]["rbdpko"], lhv_cfg["rbdpko"]),
            ("PKFAD", ref_cfg["pkfad_per_pko"], pr_cfg["stage2b_pko_refining_2020_2022_2024"]["pkfad"], lhv_cfg["pkfad"]),
        ]),
        ("Stage 3: Transesterification (per 1.000 t RBDPO)", 41, [
            ("FAME", tr_cfg["fame_per_rbdpo"], pr_cfg["stage3_transesterification_2020_2024"]["fame"], "=C16"),
            ("Crude_Glycerine", tr_cfg["glycerine_per_rbdpo"], pr_cfg["stage3_transesterification_2020_2024"]["crude_glycerine"], lhv_cfg["crude_glycerine"]),
        ]),
    ]

    for s_label, r0, items in stages:
        r_end = r0 + len(items) - 1
        r_tot = r_end + 1
        for i, (pname, yv, pv, lv) in enumerate(items):
            r = r0 + i
            ws_p.cell(row=r, column=1, value=pname).font = F_TEXT
            ws_p.cell(row=r, column=1).alignment = AL_LEFT
            is_y_formula = isinstance(yv, str) and yv.startswith("=")
            c_y = ws_p.cell(row=r, column=2, value=yv if is_y_formula else float(yv))
            c_y.font = F_FORMULA if is_y_formula else F_INPUT; c_y.number_format = FMT_DEC6; c_y.alignment = AL_RIGHT
            c_p = ws_p.cell(row=r, column=3, value=float(pv)); c_p.font = F_INPUT; c_p.number_format = FMT_USD; c_p.alignment = AL_RIGHT
            is_l_formula = isinstance(lv, str) and lv.startswith("=")
            c_l = ws_p.cell(row=r, column=4, value=lv if is_l_formula else float(lv))
            c_l.font = F_FORMULA if is_l_formula else F_INPUT; c_l.number_format = FMT_DEC2; c_l.alignment = AL_RIGHT
            c_v = ws_p.cell(row=r, column=5, value=f"=B{r}*C{r}"); c_v.font = F_FORMULA; c_v.number_format = FMT_USD; c_v.alignment = AL_RIGHT
            c_es = ws_p.cell(row=r, column=6, value=f"=E{r}/$E${r_tot}"); c_es.font = F_FORMULA; c_es.number_format = FMT_PCT2; c_es.alignment = AL_RIGHT
            c_en = ws_p.cell(row=r, column=7, value=f"=(B{r}*D{r})/SUMPRODUCT($B${r0}:$B${r_end},$D${r0}:$D${r_end})"); c_en.font = F_FORMULA; c_en.number_format = FMT_PCT2; c_en.alignment = AL_RIGHT
            c_ms = ws_p.cell(row=r, column=8, value=f"=B{r}/$B${r_tot}"); c_ms.font = F_FORMULA; c_ms.number_format = FMT_PCT2; c_ms.alignment = AL_RIGHT
            ws_p.cell(row=r, column=9, value="")
            for ci in range(1, 10):
                ws_p.cell(row=r, column=ci).border = BDR_CELL
            ws_p.row_dimensions[r].height = 19
        # Stage subtotal row
        ws_p.cell(row=r_tot, column=1, value=s_label).font = F_BOLD
        ws_p.cell(row=r_tot, column=1).alignment = AL_LEFT
        ws_p.cell(row=r_tot, column=2, value=f"=SUM(B{r0}:B{r_end})").number_format = FMT_DEC6
        ws_p.cell(row=r_tot, column=3, value="")
        ws_p.cell(row=r_tot, column=4, value="")
        ws_p.cell(row=r_tot, column=5, value=f"=SUM(E{r0}:E{r_end})").number_format = FMT_USD
        ws_p.cell(row=r_tot, column=6, value=f"=SUM(F{r0}:F{r_end})").number_format = FMT_PCT2
        ws_p.cell(row=r_tot, column=7, value=f"=SUM(G{r0}:G{r_end})").number_format = FMT_PCT2
        ws_p.cell(row=r_tot, column=8, value=f"=SUM(H{r0}:H{r_end})").number_format = FMT_PCT2
        ws_p.cell(row=r_tot, column=9, value=f"=MAX(E{r0}:E{r_end})/MIN(E{r0}:E{r_end})").number_format = "0.00"
        for ci in range(1, 10):
            cell = ws_p.cell(row=r_tot, column=ci)
            cell.font = F_BOLD; cell.fill = FILL_TOT; cell.border = BDR_TOT
            if ci >= 2:
                cell.alignment = AL_RIGHT
        ws_p.row_dimensions[r_tot].height = 20

    # Section D: Chained 4-Track Co-Product Multipliers (Rows 45-61)
    # EXACT multiplier table rows: 47..57 (FFB, CPO, PKO, PKM, PKS, RBDPO, PFAD, RBDPKO, PKFAD, FAME, Crude_Glycerine)
    # Columns: B=Economic, C=Hybrid, D=Full-Chain Energy, E=Full-Chain Mass
    style_banner(ws_p, 45, 9, "D. Live Chained Co-Product Allocation Multipliers (t FFB-eq COC / t product) & Gate Conservation Proof", is_title=False)
    hdrs_d = [
        "Product", "Track 1: Economic\n(Primary / PACT v3.0)", "Track 2: Hybrid\n(Econ -> Energy FAME)",
        "Track 3: Full-Chain\nEnergy (LHV)", "Track 4: Full-Chain\nMass", "Product Chain Stage", "", "", ""
    ]
    ws_p.merge_cells("F46:I46")
    for ci, h in enumerate(hdrs_d[:6], 1):
        c = ws_p.cell(row=46, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    for ci in range(7, 10):
        ws_p.cell(row=46, column=ci).fill = FILL_HDR; ws_p.cell(row=46, column=ci).border = BDR_HDR
    ws_p.row_dimensions[46].height = 28

    mult_specs = [
        ("FFB", "=1", "=1", "=1", "=1", "Farm / Plantation Gate (base unit)"),
        ("CPO", "=F30/B30", "=B48", "=G30/B30", "=H30/B30", "Stage 1: Mill + KCP"),
        ("PKO", "=F31/B31", "=B49", "=G31/B31", "=H31/B31", "Stage 1: Mill + KCP"),
        ("PKM", "=F32/B32", "=B50", "=G32/B32", "=H32/B32", "Stage 1: Mill + KCP"),
        ("PKS", "=F33/B33", "=B51", "=G33/B33", "=H33/B33", "Stage 1: Mill + KCP (exiting export floor only)"),
        ("RBDPO", "=B48*(F35/B35)", "=C48*(F35/B35)", "=D48*(G35/B35)", "=E48*(H35/B35)", "Stage 2a: CPO Physical Refining"),
        ("PFAD", "=B48*(F36/B36)", "=C48*(F36/B36)", "=D48*(G36/B36)", "=E48*(H36/B36)", "Stage 2a: CPO Physical Refining"),
        ("RBDPKO", "=B49*(F38/B38)", "=C49*(F38/B38)", "=D49*(G38/B38)", "=E49*(H38/B38)", "Stage 2b: PKO Physical Refining"),
        ("PKFAD", "=B49*(F39/B39)", "=C49*(F39/B39)", "=D49*(G39/B39)", "=E49*(H39/B39)", "Stage 2b: PKO Physical Refining"),
        ("FAME", "=B52*(F41/B41)", "=C52*(G41/B41)", "=D52*(G41/B41)", "=E52*(H41/B41)", "Stage 3: Transesterification (biodiesel)"),
        ("Crude_Glycerine", "=B52*(F42/B42)", "=C52*(G42/B42)", "=D52*(G42/B42)", "=E52*(H42/B42)", "Stage 3: Transesterification co-product"),
    ]
    for i, (pname, fe, fh, fen, fm, stage_desc) in enumerate(mult_specs):
        r = 47 + i
        ws_p.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        ws_p.cell(row=r, column=1, value=pname).font = F_BOLD
        ws_p.cell(row=r, column=1).alignment = AL_LEFT
        for ci, formula in [(2, fe), (3, fh), (4, fen), (5, fm)]:
            c = ws_p.cell(row=r, column=ci, value=formula)
            c.font = F_FORMULA; c.number_format = FMT_DEC6; c.alignment = AL_RIGHT
        ws_p.cell(row=r, column=6, value=stage_desc).font = F_TEXT
        ws_p.cell(row=r, column=6).alignment = AL_LEFT
        for ci in range(1, 10):
            ws_p.cell(row=r, column=ci).border = BDR_CELL
            if i % 2 == 1:
                ws_p.cell(row=r, column=ci).fill = FILL_ZEBRA
        ws_p.row_dimensions[r].height = 19

    # Conservation proof rows (Rows 58-60): Gate 1, Gate 2, Gate 3 == 1.000000 for ALL 4 tracks!
    cons_specs = [
        ("Conservation Check — Gate 1 (Mill+KCP = 1.0)",
         lambda col: f"=$B$30*{col}48+$B$31*{col}49+$B$32*{col}50+$B$33*{col}51"),
        ("Conservation Check — Gate 2 (Refineries = 1.0)",
         lambda col: f"=$B$30*($B$35*{col}52+$B$36*{col}53)+$B$31*($B$38*{col}54+$B$39*{col}55)+$B$32*{col}50+$B$33*{col}51"),
        ("Conservation Check — Gate 3 (Biodiesel = 1.0)",
         lambda col: f"=$B$30*($B$35*($B$41*{col}56+$B$42*{col}57)+$B$36*{col}53)+$B$31*($B$38*{col}54+$B$39*{col}55)+$B$32*{col}50+$B$33*{col}51"),
    ]
    for i, (lbl, fgen) in enumerate(cons_specs):
        r = 58 + i
        ws_p.merge_cells(start_row=r, start_column=6, end_row=r, end_column=9)
        ws_p.cell(row=r, column=1, value=lbl).font = F_BOLD
        ws_p.cell(row=r, column=1).alignment = AL_LEFT
        for ci, col_l in [(2, "B"), (3, "C"), (4, "D"), (5, "E")]:
            c = ws_p.cell(row=r, column=ci, value=fgen(col_l))
            c.font = F_BOLD; c.number_format = FMT_DEC6; c.alignment = AL_RIGHT
        ws_p.cell(row=r, column=6, value="Exact 100.0000% land-COC conservation across exiting products").font = F_NOTE
        ws_p.cell(row=r, column=6).alignment = AL_LEFT
        for ci in range(1, 10):
            ws_p.cell(row=r, column=ci).fill = FILL_PASS
            ws_p.cell(row=r, column=ci).border = BDR_TOT if i == 2 else BDR_CELL
        ws_p.row_dimensions[r].height = 20

    set_col_widths(ws_p, {1: 38, 2: 18, 3: 18, 4: 18, 5: 30, 6: 18, 7: 18, 8: 18, 9: 18})
    configure_print(ws_p, landscape=True, fit_w=1, fit_h=0)

    # =========================================================================
    # SHEET 4 (built before Sheet 3 so exact column coordinates are crystal clear):
    # Kabupaten_514_Master — 514 rows (Rows 4..517)
    # =========================================================================
    # Create Summary_National_Provinces as Sheet 3 first to preserve clean tab order!
    ws_sum = wb.create_sheet("Summary_National_Provinces")
    ws_kab = wb.create_sheet("Kabupaten_514_Master")
    K_NAME = "Kabupaten_514_Master"

    # Exact column map for Kabupaten_514_Master (46 columns: A..AT)
    kab_headers = [
        # Metadata (A-J)
        "Prov Code", "Kab Code", "Province", "Kabupaten / Kota", "Island (FREL)",
        "GID_1 (GADM4.1)", "GID_2 (GADM4.1)", "Producing Flag", "Ind Alloc Method", "Spatial Basis",
        # Verified 5-yr (2020-2024) Inputs (K-T, blue)
        "PR TBM (ha)", "PR TM (ha)", "PR TR (ha)", "PR CPO (t)",
        "Ind TBM (ha)", "Ind TM (ha)", "Ind TR (ha)", "Ind CPO (t)",
        "Descals 2024 Total (ha)", "Descals 2024 Peat (ha)",
        # Live Derived Area, Production & Spatial Fractions (U-AC, black/green)
        "Total TBM (ha)", "Total TM (ha)", "Total TR (ha)", "Total TM+TBM (ha)", "Total Planted (ha)",
        "Total CPO (t)", "Total FFB (t)", "Peat Share (f_peat)", "TM+TBM × Peat Share (ha)",
        # Yields (AD-AH)
        "5-yr FFB Yield TM+TBM (t/ha)", "5-yr FFB Yield TM-only (t/ha)", "5-yr FFB Yield Planted (t/ha)",
        "3-yr (2022-24) FFB Yield (t/ha)", "2024 1-yr FFB Yield (t/ha)",
        # Reference Carbon Stocks & Track A Pool 1 Benchmark (AI-AL)
        "MoEF FREL Native C (t C/ha)", "Searchinger ED3 (t C/ha)", "Searchinger ED4 (t C/ha)",
        "Track A 4% Biomass+DOM+min SOC (t CO2/ha/yr)",
        # Live Per-Hectare COC (AM-AS, exact IPCC pools)
        "Track B 25yr: Biomass+DOM+min SOC (t CO2/ha/yr)",
        "Drained organic soil (peat) — IPCC (t CO2/ha/yr)",
        "Drained organic soil (peat) — SEA Subsidence (t CO2/ha/yr)",
        "Track B 25yr Primary Total (t CO2e/ha/yr)",
        "Track B 25yr SEA Subsidence Peat Total (t CO2e/ha/yr)",
        "Track B 25yr Zero Mineral SOC Total (t CO2e/ha/yr)",
        "Track A 4% IPCC Peat Total (t CO2e/ha/yr)",
        # Live Per-Tonne FFB & Headline CPO / FAME (AT-BB)
        "FFB: Biomass+DOM+min SOC (t CO2e/t)",
        "FFB: Drained organic soil IPCC (t CO2e/t)",
        "FFB: Track B 25yr Primary Total (t CO2e/t)",
        "FFB: Track B 25yr SEA Subsidence Peat (t CO2e/t)",
        "FFB: Track B 25yr TM-only (t CO2e/t)",
        "FFB: Track B 25yr 2024 1-yr (t CO2e/t)",
        "FFB: Track A 4% IPCC Peat (t CO2e/t)",
        "CPO (Econ): Track B 25yr Primary (t CO2e/t)",
        "FAME (Econ): Track B 25yr Primary (g CO2e/MJ)",
        # Live Annual LU_COC Aggregation Helpers for SUMIFS (BC-BH, t CO2e/yr)
        "LU_COC: Track B Pool 1 (t CO2/yr)",
        "LU_COC: Peat IPCC (t CO2/yr)",
        "LU_COC: Peat SEA Subsidence (t CO2/yr)",
        "LU_COC: Track B Primary Total (t CO2e/yr)",
        "LU_COC: Track B Primary TM-only (t CO2e/yr)",
        "LU_COC: Track A 4% IPCC Total (t CO2e/yr)",
        # GADM 4.1 Match Provenance Flag (BI: col 61)
        "GADM 4.1 Match Status",
    ]
    n_kcols = len(kab_headers)  # 61 cols (A..BI)
    assert n_kcols == 61

    style_banner(ws_kab, 1, n_kcols, "Indonesia 514 Kabupatens/Kotas Master Oil Palm COC Table (2020–2024 5-Year Moving Average | Track B 25-yr Primary & Track A 4% Benchmark)", is_title=True)
    ws_kab.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_kcols)
    ws_kab["A2"].value = "Blue = verified statistical/spatial inputs | Black/Green = live Excel formulas referencing Parameters_and_Allocation | Blank COC cells indicate non-producing districts (0 FFB)."
    ws_kab["A2"].font = F_SUBTITLE; ws_kab["A2"].alignment = AL_LEFT
    ws_kab.row_dimensions[2].height = 18

    for ci, h in enumerate(kab_headers, 1):
        c = ws_kab.cell(row=3, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    ws_kab.row_dimensions[3].height = 48

    r_start_k = 4
    r_end_k = r_start_k + len(master_rows) - 1  # 517

    for idx, row in enumerate(master_rows):
        r = r_start_k + idx
        # Metadata (A-J: cols 1-10)
        meta = [
            row["province_geocode"], row["kabupaten_geocode"], row["province_name"], row["kabupaten_name"],
            row["island_frel"], row["gid_1_gadm41"], row["gid_2_gadm41"],
            int(row["is_palm_producing"]), row["ind_allocation_method"], row["spatial_basis"],
        ]
        for ci, v in enumerate(meta, 1):
            c = ws_kab.cell(row=r, column=ci, value=v)
            c.font = F_TEXT if ci != 8 else F_INPUT
            c.alignment = AL_CENTER if ci in (1, 2, 5, 6, 7, 8) else AL_LEFT
            c.border = BDR_CELL

        # Verified Inputs (K-T: cols 11-20)
        inp_vals = [
            float(row["pr_tbm_ha"]), float(row["pr_tm_ha"]), float(row["pr_tr_ha"]), float(row["pr_cpo_t"]),
            float(row["ind_tbm_ha"]), float(row["ind_tm_ha"]), float(row["ind_tr_ha"]), float(row["ind_cpo_t"]),
            float(row["descals2024_total_ha"]), float(row["descals2024_peat_ha"]),
        ]
        for i_in, v in enumerate(inp_vals):
            ci = 11 + i_in
            c = ws_kab.cell(row=r, column=ci, value=v)
            c.font = F_INPUT; c.number_format = FMT_DEC1; c.alignment = AL_RIGHT; c.border = BDR_CELL

        # Live Derived Area & Production (U-AC: cols 21-29)
        # U=Total TBM, V=Total TM, W=Total TR, X=Total TM+TBM, Y=Total Planted, Z=Total CPO, AA=Total FFB, AB=Peat Share, AC=TM+TBM*Peat
        formulas_area = [
            (21, f"=K{r}+O{r}", FMT_DEC1, F_FORMULA),
            (22, f"=L{r}+P{r}", FMT_DEC1, F_FORMULA),
            (23, f"=M{r}+Q{r}", FMT_DEC1, F_FORMULA),
            (24, f"=V{r}+U{r}", FMT_DEC1, F_FORMULA),
            (25, f"=X{r}+W{r}", FMT_DEC1, F_FORMULA),
            (26, f"=N{r}+R{r}", FMT_DEC1, F_FORMULA),
            (27, f"=Z{r}/{P_NAME}!$C$15", FMT_DEC1, F_LINK),
            (28, f'=IF(H{r}=1,IF(S{r}>0,T{r}/S{r},0),"—")', FMT_PCT2, F_FORMULA),
            (29, f"=IF(H{r}=1,X{r}*AB{r},0)", FMT_DEC1, F_FORMULA),
        ]
        for ci, form, nf, fn in formulas_area:
            c = ws_kab.cell(row=r, column=ci, value=form)
            c.font = fn; c.number_format = nf; c.alignment = AL_RIGHT; c.border = BDR_CELL

        # Yields (AD-AH: cols 30-34)
        # AD=5yr TM+TBM, AE=5yr TM-only, AF=5yr All Planted (live!), AG=3yr MA (input comparator), AH=2024 1yr (input comparator)
        for ci, form in [
            (30, f'=IF(AND(H{r}=1,X{r}>0),AA{r}/X{r},"—")'),
            (31, f'=IF(AND(H{r}=1,V{r}>0),AA{r}/V{r},"—")'),
            (32, f'=IF(AND(H{r}=1,Y{r}>0),AA{r}/Y{r},"—")'),
        ]:
            c = ws_kab.cell(row=r, column=ci, value=form)
            c.font = F_FORMULA; c.number_format = FMT_DEC3; c.alignment = AL_RIGHT; c.border = BDR_CELL

        for ci, key in [(33, "yield_ffb_3yr_2022_2024_tm_tbm_t_ha"), (34, "yield_ffb_2024_1yr_tm_tbm_t_ha")]:
            v = parse_opt_float(row[key])
            c = ws_kab.cell(row=r, column=ci, value=v if v is not None else "—")
            c.font = F_INPUT; c.number_format = FMT_DEC3; c.alignment = AL_RIGHT; c.border = BDR_CELL

        # Reference Carbon Stocks & Track A Pool 1 (AI-AL: cols 35-38)
        # AI (35): Live INDEX/MATCH on MoEF FREL Dryland*(1-f_peat) + Swamp*f_peat!
        c_frel = ws_kab.cell(
            row=r, column=35,
            value=f'=IF(H{r}=1,(1-AB{r})*INDEX({P_NAME}!$B$20:$B$26,MATCH(E{r},{P_NAME}!$A$20:$A$26,0))+AB{r}*INDEX({P_NAME}!$C$20:$C$26,MATCH(E{r},{P_NAME}!$A$20:$A$26,0)),"—")'
        )
        c_frel.font = F_LINK; c_frel.number_format = FMT_DEC3; c_frel.alignment = AL_RIGHT; c_frel.border = BDR_CELL

        for ci, key in [
            (36, "ed3_cnat_biomass_dom_tc_ha"),
            (37, "ed4_cnat_mineral_soil1m_tc_ha"),
            (38, "coc_ha_trackA_4pct_biomass_dom_min_soc_tco2_ha_yr"),
        ]:
            v = parse_opt_float(row[key])
            c = ws_kab.cell(row=r, column=ci, value=v if v is not None else "—")
            c.font = F_INPUT; c.number_format = FMT_DEC3 if ci < 38 else FMT_DEC4; c.alignment = AL_RIGHT; c.border = BDR_CELL

        # Live Per-Hectare COC (AM-AS: cols 39-45)
        per_ha_formulas = [
            (39, f'=IF(H{r}=1,(MAX(0,AI{r}-{P_NAME}!$C$9)+(1-AB{r})*{P_NAME}!$C$10)*{P_NAME}!$C$5/{P_NAME}!$C$6,"—")', F_LINK),
            (40, f'=IF(H{r}=1,AB{r}*{P_NAME}!$C$12,"—")', F_LINK),
            (41, f'=IF(H{r}=1,AB{r}*{P_NAME}!$C$13,"—")', F_LINK),
            (42, f'=IF(H{r}=1,AM{r}+AN{r},"—")', F_FORMULA),
            (43, f'=IF(H{r}=1,AM{r}+AO{r},"—")', F_FORMULA),
            (44, f'=IF(H{r}=1,MAX(0,AI{r}-{P_NAME}!$C$9)*{P_NAME}!$C$5/{P_NAME}!$C$6+AN{r},"—")', F_LINK),
            (45, f'=IF(AND(H{r}=1,ISNUMBER(AL{r})),AL{r}+AN{r},"—")', F_FORMULA),
        ]
        for ci, form, fn in per_ha_formulas:
            c = ws_kab.cell(row=r, column=ci, value=form)
            c.font = fn; c.number_format = FMT_DEC4; c.alignment = AL_RIGHT; c.border = BDR_CELL

        # Live Per-Tonne FFB & Headline CPO / FAME (AT-BB: cols 46-54)
        per_t_formulas = [
            (46, f'=IF(AND(H{r}=1,ISNUMBER(AD{r})),AM{r}/AD{r},"—")', FMT_DEC4, F_FORMULA),
            (47, f'=IF(AND(H{r}=1,ISNUMBER(AD{r})),AN{r}/AD{r},"—")', FMT_DEC4, F_FORMULA),
            (48, f'=IF(AND(H{r}=1,ISNUMBER(AD{r})),AP{r}/AD{r},"—")', FMT_DEC4, F_FORMULA),
            (49, f'=IF(AND(H{r}=1,ISNUMBER(AD{r})),AQ{r}/AD{r},"—")', FMT_DEC4, F_FORMULA),
            (50, f'=IF(AND(H{r}=1,ISNUMBER(AE{r})),AP{r}/AE{r},"—")', FMT_DEC4, F_FORMULA),
            (51, f'=IF(AND(H{r}=1,ISNUMBER(AH{r})),AP{r}/AH{r},"—")', FMT_DEC4, F_FORMULA),
            (52, f'=IF(AND(H{r}=1,ISNUMBER(AD{r}),ISNUMBER(AS{r})),AS{r}/AD{r},"—")', FMT_DEC4, F_FORMULA),
            (53, f'=IF(ISNUMBER(AV{r}),AV{r}*{P_NAME}!$B$48,"—")', FMT_DEC3, F_LINK),
            (54, f'=IF(ISNUMBER(AV{r}),AV{r}*{P_NAME}!$B$56*1000/{P_NAME}!$C$16,"—")', FMT_DEC1, F_LINK),
        ]
        for ci, form, nf, fn in per_t_formulas:
            c = ws_kab.cell(row=r, column=ci, value=form)
            c.font = fn; c.number_format = nf; c.alignment = AL_RIGHT; c.border = BDR_CELL

        # Live Annual LU_COC Aggregation Helpers (BC-BH: cols 55-60, numeric 0 when non-producing so SUMIFS never misses!)
        lu_formulas = [
            (55, f"=IF(H{r}=1,X{r}*AM{r},0)"),
            (56, f"=IF(H{r}=1,X{r}*AN{r},0)"),
            (57, f"=IF(H{r}=1,X{r}*AO{r},0)"),
            (58, f"=IF(H{r}=1,X{r}*AP{r},0)"),
            (59, f"=IF(H{r}=1,V{r}*AP{r},0)"),
            (60, f"=IF(AND(H{r}=1,ISNUMBER(AS{r})),X{r}*AS{r},0)"),
        ]
        for ci, form in lu_formulas:
            c = ws_kab.cell(row=r, column=ci, value=form)
            c.font = F_FORMULA; c.number_format = FMT_INT; c.alignment = AL_RIGHT; c.border = BDR_CELL

        c_gs = ws_kab.cell(row=r, column=61, value=row["gadm_match_status"])
        c_gs.font = F_TEXT; c_gs.alignment = AL_LEFT; c_gs.border = BDR_CELL

        ws_kab.row_dimensions[r].height = 18

    # National Total Row at Row 518 on Kabupaten_514_Master
    r_ktot = r_end_k + 1  # 518
    ws_kab.cell(row=r_ktot, column=3, value="INDONESIA (TOTAL — 514 KABUPATENS)").font = F_BOLD
    ws_kab.cell(row=r_ktot, column=3).alignment = AL_LEFT
    ws_kab.cell(row=r_ktot, column=8, value=f"=SUM(H{r_start_k}:H{r_end_k})").number_format = FMT_INT
    for ci in list(range(11, 28)) + [29] + list(range(55, 61)):
        col_l = get_column_letter(ci)
        c = ws_kab.cell(row=r_ktot, column=ci, value=f"=SUM({col_l}{r_start_k}:{col_l}{r_end_k})")
        c.number_format = FMT_INT if ci >= 55 else FMT_DEC1
    # Producing-district denominators ensure 3 zero-CPO districts (35.74 ha) never dilute per-ha COC or yield
    prod_tmtbm_expr = f"SUMIF(H{r_start_k}:H{r_end_k},1,X{r_start_k}:X{r_end_k})"
    prod_tm_expr = f"SUMIF(H{r_start_k}:H{r_end_k},1,V{r_start_k}:V{r_end_k})"
    prod_pl_expr = f"SUMIF(H{r_start_k}:H{r_end_k},1,Y{r_start_k}:Y{r_end_k})"
    ws_kab.cell(row=r_ktot, column=28, value=f"=AC{r_ktot}/{prod_tmtbm_expr}").number_format = FMT_PCT2
    ws_kab.cell(row=r_ktot, column=30, value=f"=AA{r_ktot}/{prod_tmtbm_expr}").number_format = FMT_DEC3
    ws_kab.cell(row=r_ktot, column=31, value=f"=AA{r_ktot}/{prod_tm_expr}").number_format = FMT_DEC3
    ws_kab.cell(row=r_ktot, column=32, value=f"=AA{r_ktot}/{prod_pl_expr}").number_format = FMT_DEC3
    # Area-weighted per-ha national means & production-weighted per-t national means
    ws_kab.cell(row=r_ktot, column=39, value=f"=BC{r_ktot}/{prod_tmtbm_expr}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=40, value=f"=BD{r_ktot}/{prod_tmtbm_expr}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=41, value=f"=BE{r_ktot}/{prod_tmtbm_expr}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=42, value=f"=BF{r_ktot}/{prod_tmtbm_expr}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=43, value=f"=(BC{r_ktot}+BE{r_ktot})/{prod_tmtbm_expr}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=45, value=f"=BH{r_ktot}/{prod_tmtbm_expr}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=46, value=f"=BC{r_ktot}/AA{r_ktot}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=47, value=f"=BD{r_ktot}/AA{r_ktot}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=48, value=f"=BF{r_ktot}/AA{r_ktot}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=49, value=f"=(BC{r_ktot}+BE{r_ktot})/AA{r_ktot}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=50, value=f"=BG{r_ktot}/AA{r_ktot}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=52, value=f"=BH{r_ktot}/AA{r_ktot}").number_format = FMT_DEC4
    ws_kab.cell(row=r_ktot, column=53, value=f"=AV{r_ktot}*{P_NAME}!$B$48").number_format = FMT_DEC3
    ws_kab.cell(row=r_ktot, column=54, value=f"=AV{r_ktot}*{P_NAME}!$B$56*1000/{P_NAME}!$C$16").number_format = FMT_DEC1
    for ci in range(1, n_kcols + 1):
        cell = ws_kab.cell(row=r_ktot, column=ci)
        cell.font = F_BOLD; cell.fill = FILL_TOT; cell.border = BDR_TOT
        if 8 <= ci <= 60:
            cell.alignment = AL_RIGHT
    ws_kab.row_dimensions[r_ktot].height = 22
    ws_kab.freeze_panes = "E4"
    set_col_widths(ws_kab, {
        1: 10, 2: 10, 3: 24, 4: 28, 5: 16, 6: 13, 7: 15, 8: 11, 9: 22, 10: 24,
        **{c: 15 for c in range(11, 61)},
        61: 28,
    })
    configure_print(ws_kab, landscape=True, title_rows="1:3", fit_w=3, fit_h=0, title_cols="A:D")

    # =========================================================================
    # SHEET 3: Summary_National_Provinces (100% LIVE SUMIFS OVER SHEET 4!)
    # =========================================================================
    sum_headers = [
        "Prov Code", "Province", "Island (FREL)", "Producing\nKabs",
        "TM\n(ha)", "TBM\n(ha)", "TM + TBM\n(ha)", "Total CPO\n(t/yr)", "Total FFB\n(t/yr)",
        "Peat Share\n(TM+TBM wtd)", "5-yr FFB Yield\nTM+TBM (t/ha)", "5-yr FFB Yield\nTM-only (t/ha)",
        "LU_COC: Biomass+DOM+min SOC\n(Mt CO2/yr)", "LU_COC: Drained organic soil\n(Mt CO2/yr)",
        "LU_COC: Track B 25yr Total\n(Mt CO2e/yr)", "LU_COC: Track A 4% Total\n(Mt CO2e/yr)",
        "Per-ha: Biomass+DOM+min SOC\n(t CO2/ha/yr)", "Per-ha: Drained organic soil\n(t CO2/ha/yr)",
        "Per-ha: Track B 25yr Total\n(t CO2e/ha/yr)", "Per-ha: SEA Subsidence\n(t CO2e/ha/yr)",
        "Per-ha: Track A 4% Total\n(t CO2e/ha/yr)",
        "FFB: Track B 25yr Primary\n(t CO2e/t)", "FFB: Track A 4% IPCC Peat\n(t CO2e/t)",
        "CPO (Econ): Track B 25yr\n(t CO2e/t)", "CPO (Econ): SEA Subsidence\n(t CO2e/t)",
        "CPO (Econ): TM-only\n(t CO2e/t)", "CPO (Econ): Track A 4%\n(t CO2e/t)",
        "CPO (Energy): Track B 25yr\n(t CO2e/t)", "CPO (Mass): Track B 25yr\n(t CO2e/t)",
        "FAME (Econ): Track B 25yr\n(g CO2e/MJ)", "FAME (Hybrid): Track B 25yr\n(g CO2e/MJ)",
        "FAME (Energy): Track B 25yr\n(g CO2e/MJ)", "FAME (Mass): Track B 25yr\n(g CO2e/MJ)",
    ]
    n_scols = len(sum_headers)  # 33 cols (A..AG)
    style_banner(ws_sum, 1, n_scols, "Indonesia 38-Province & National Oil Palm COC Summary (2020–2024 5-Yr MA | Track B 25-Yr Primary | 100% Live Formulas)", is_title=True)
    ws_sum.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_scols)
    ws_sum["A2"].value = "All provincial and national figures are computed dynamically via SUMIFS/COUNTIFS over Kabupaten_514_Master and chained multipliers from Parameters_and_Allocation."
    ws_sum["A2"].font = F_SUBTITLE; ws_sum["A2"].alignment = AL_LEFT
    ws_sum.row_dimensions[2].height = 18

    for ci, h in enumerate(sum_headers, 1):
        c = ws_sum.cell(row=3, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    ws_sum.row_dimensions[3].height = 46

    KR = f"{K_NAME}!$A${r_start_k}:$A${r_end_k}"
    KH = f"{K_NAME}!$H${r_start_k}:$H${r_end_k}"
    def ksum(col: str, r_prov: int) -> str:
        return f"SUMIFS({K_NAME}!${col}${r_start_k}:${col}${r_end_k},{KR},$A{r_prov})"
    def ksum_prod(col: str, r_prov: int) -> str:
        return f"SUMIFS({K_NAME}!${col}${r_start_k}:${col}${r_end_k},{KR},$A{r_prov},{KH},1)"

    for idx, prow in enumerate(provs_38):
        r = 4 + idx  # rows 4..41
        ws_sum.cell(row=r, column=1, value=prow["province_geocode"]).alignment = AL_CENTER
        ws_sum.cell(row=r, column=1).font = F_TEXT
        ws_sum.cell(row=r, column=2, value=prow["province_name"]).alignment = AL_LEFT
        ws_sum.cell(row=r, column=2).font = F_BOLD
        ws_sum.cell(row=r, column=3, value=prow["island_frel"]).alignment = AL_CENTER
        ws_sum.cell(row=r, column=3).font = F_TEXT

        p_tmtbm = ksum_prod("X", r)
        p_tm = ksum_prod("V", r)
        row_forms = [
            (4, f'=COUNTIFS({KR},$A{r},{KH},1)', FMT_INT, F_LINK),
            (5, f"={ksum('V', r)}", FMT_INT, F_LINK),
            (6, f"={ksum('U', r)}", FMT_INT, F_LINK),
            (7, f"={ksum('X', r)}", FMT_INT, F_LINK),
            (8, f"={ksum('Z', r)}", FMT_INT, F_LINK),
            (9, f"={ksum('AA', r)}", FMT_INT, F_LINK),
            (10, f'=IF({p_tmtbm}>0,{ksum("AC", r)}/({p_tmtbm}),"—")', FMT_PCT, F_LINK),
            (11, f'=IF(AND({p_tmtbm}>0,I{r}>0),I{r}/({p_tmtbm}),"—")', FMT_DEC2, F_LINK),
            (12, f'=IF(AND({p_tm}>0,I{r}>0),I{r}/({p_tm}),"—")', FMT_DEC2, F_LINK),
            # LU_COC Mt CO2e/yr (M-P: cols 13-16)
            (13, f'=IF(I{r}>0,{ksum("BC", r)}/1000000,"—")', FMT_DEC3, F_LINK),
            (14, f'=IF(I{r}>0,{ksum("BD", r)}/1000000,"—")', FMT_DEC3, F_LINK),
            (15, f'=IF(I{r}>0,{ksum("BF", r)}/1000000,"—")', FMT_DEC3, F_LINK),
            (16, f'=IF(I{r}>0,{ksum("BH", r)}/1000000,"—")', FMT_DEC3, F_LINK),
            # Per-ha t CO2e/ha/yr (Q-U: cols 17-21) — divided by producing-district TM+TBM
            (17, f'=IF(AND({p_tmtbm}>0,I{r}>0),M{r}*1000000/({p_tmtbm}),"—")', FMT_DEC2, F_LINK),
            (18, f'=IF(AND({p_tmtbm}>0,I{r}>0),N{r}*1000000/({p_tmtbm}),"—")', FMT_DEC2, F_LINK),
            (19, f'=IF(AND({p_tmtbm}>0,I{r}>0),O{r}*1000000/({p_tmtbm}),"—")', FMT_DEC2, F_LINK),
            (20, f'=IF(AND({p_tmtbm}>0,I{r}>0),({ksum("BC", r)}+{ksum("BE", r)})/({p_tmtbm}),"—")', FMT_DEC2, F_LINK),
            (21, f'=IF(AND({p_tmtbm}>0,I{r}>0),P{r}*1000000/({p_tmtbm}),"—")', FMT_DEC2, F_LINK),
            # Per-t FFB (V-W: cols 22-23)
            (22, f'=IF(I{r}>0,O{r}*1000000/I{r},"—")', FMT_DEC4, F_FORMULA),
            (23, f'=IF(I{r}>0,P{r}*1000000/I{r},"—")', FMT_DEC4, F_FORMULA),
            # Per-t CPO across tracks & sensitivities (X-AC: cols 24-29)
            (24, f'=IF(ISNUMBER(V{r}),V{r}*{P_NAME}!$B$48,"—")', FMT_DEC3, F_LINK),
            (25, f'=IF(I{r}>0,(({ksum("BC", r)}+{ksum("BE", r)})/I{r})*{P_NAME}!$B$48,"—")', FMT_DEC3, F_LINK),
            (26, f'=IF(I{r}>0,({ksum("BG", r)}/I{r})*{P_NAME}!$B$48,"—")', FMT_DEC3, F_LINK),
            (27, f'=IF(ISNUMBER(W{r}),W{r}*{P_NAME}!$B$48,"—")', FMT_DEC3, F_LINK),
            (28, f'=IF(ISNUMBER(V{r}),V{r}*{P_NAME}!$D$48,"—")', FMT_DEC3, F_LINK),
            (29, f'=IF(ISNUMBER(V{r}),V{r}*{P_NAME}!$E$48,"—")', FMT_DEC3, F_LINK),
            # Per-MJ FAME across all 4 allocation tracks (AD-AG: cols 30-33)
            (30, f'=IF(ISNUMBER(V{r}),V{r}*{P_NAME}!$B$56*1000/{P_NAME}!$C$16,"—")', FMT_DEC1, F_LINK),
            (31, f'=IF(ISNUMBER(V{r}),V{r}*{P_NAME}!$C$56*1000/{P_NAME}!$C$16,"—")', FMT_DEC1, F_LINK),
            (32, f'=IF(ISNUMBER(V{r}),V{r}*{P_NAME}!$D$56*1000/{P_NAME}!$C$16,"—")', FMT_DEC1, F_LINK),
            (33, f'=IF(ISNUMBER(V{r}),V{r}*{P_NAME}!$E$56*1000/{P_NAME}!$C$16,"—")', FMT_DEC1, F_LINK),
        ]
        for ci, form, nf, fn in row_forms:
            c = ws_sum.cell(row=r, column=ci, value=form)
            c.font = fn; c.number_format = nf; c.alignment = AL_RIGHT
        for ci in range(1, n_scols + 1):
            ws_sum.cell(row=r, column=ci).border = BDR_CELL
            if idx % 2 == 1:
                ws_sum.cell(row=r, column=ci).fill = FILL_ZEBRA
        ws_sum.row_dimensions[r].height = 19

    # National Row 42 on Summary_National_Provinces (100% live roll-up!)
    r_nat = 42
    ws_sum.cell(row=r_nat, column=1, value="00").alignment = AL_CENTER
    ws_sum.cell(row=r_nat, column=2, value="INDONESIA (NATIONAL TOTAL)").alignment = AL_LEFT
    ws_sum.cell(row=r_nat, column=3, value="National").alignment = AL_CENTER
    nat_prod_tmtbm = f"SUMIF({KH},1,{K_NAME}!$X${r_start_k}:$X${r_end_k})"
    nat_prod_tm = f"SUMIF({KH},1,{K_NAME}!$V${r_start_k}:$V${r_end_k})"
    nat_forms = [
        (4, "=SUM(D4:D41)", FMT_INT),
        (5, "=SUM(E4:E41)", FMT_INT),
        (6, "=SUM(F4:F41)", FMT_INT),
        (7, "=SUM(G4:G41)", FMT_INT),
        (8, "=SUM(H4:H41)", FMT_INT),
        (9, "=SUM(I4:I41)", FMT_INT),
        (10, f"={K_NAME}!AC{r_ktot}/({nat_prod_tmtbm})", FMT_PCT2),
        (11, f"=I{r_nat}/({nat_prod_tmtbm})", FMT_DEC3),
        (12, f"=I{r_nat}/({nat_prod_tm})", FMT_DEC3),
        (13, "=SUM(M4:M41)", FMT_DEC3),
        (14, "=SUM(N4:N41)", FMT_DEC3),
        (15, "=SUM(O4:O41)", FMT_DEC3),
        (16, "=SUM(P4:P41)", FMT_DEC3),
        (17, f"=M{r_nat}*1000000/({nat_prod_tmtbm})", FMT_DEC3),
        (18, f"=N{r_nat}*1000000/({nat_prod_tmtbm})", FMT_DEC3),
        (19, f"=O{r_nat}*1000000/({nat_prod_tmtbm})", FMT_DEC3),
        (20, f"=({K_NAME}!BC{r_ktot}+{K_NAME}!BE{r_ktot})/({nat_prod_tmtbm})", FMT_DEC3),
        (21, f"=P{r_nat}*1000000/({nat_prod_tmtbm})", FMT_DEC3),
        (22, f"=O{r_nat}*1000000/I{r_nat}", FMT_DEC4),
        (23, f"=P{r_nat}*1000000/I{r_nat}", FMT_DEC4),
        (24, f"=V{r_nat}*{P_NAME}!$B$48", FMT_DEC3),
        (25, f"=(({K_NAME}!BC{r_ktot}+{K_NAME}!BE{r_ktot})/I{r_nat})*{P_NAME}!$B$48", FMT_DEC3),
        (26, f"=({K_NAME}!BG{r_ktot}/I{r_nat})*{P_NAME}!$B$48", FMT_DEC3),
        (27, f"=W{r_nat}*{P_NAME}!$B$48", FMT_DEC3),
        (28, f"=V{r_nat}*{P_NAME}!$D$48", FMT_DEC3),
        (29, f"=V{r_nat}*{P_NAME}!$E$48", FMT_DEC3),
        (30, f"=V{r_nat}*{P_NAME}!$B$56*1000/{P_NAME}!$C$16", FMT_DEC1),
        (31, f"=V{r_nat}*{P_NAME}!$C$56*1000/{P_NAME}!$C$16", FMT_DEC1),
        (32, f"=V{r_nat}*{P_NAME}!$D$56*1000/{P_NAME}!$C$16", FMT_DEC1),
        (33, f"=V{r_nat}*{P_NAME}!$E$56*1000/{P_NAME}!$C$16", FMT_DEC1),
    ]
    for ci, form, nf in nat_forms:
        c = ws_sum.cell(row=r_nat, column=ci, value=form)
        c.number_format = nf; c.alignment = AL_RIGHT
    for ci in range(1, n_scols + 1):
        c = ws_sum.cell(row=r_nat, column=ci)
        c.font = F_BOLD; c.fill = FILL_TOT; c.border = BDR_TOT
    ws_sum.row_dimensions[r_nat].height = 23
    ws_sum.freeze_panes = "D4"
    set_col_widths(ws_sum, {
        1: 10, 2: 26, 3: 16, 4: 10,
        **{c: 14 for c in range(5, 13)},
        **{c: 15 for c in range(13, 34)},
    })
    configure_print(ws_sum, landscape=True, title_rows="1:3", fit_w=2, fit_h=1, title_cols="A:C")

    # =========================================================================
    # SHEET 5: Products_National_4Tracks (11 Products x 4 Tracks = 44 live rows!)
    # =========================================================================
    ws_prod = wb.create_sheet("Products_National_4Tracks")
    S_NAME = "Summary_National_Provinces"
    prod_headers = [
        "Allocation Track", "Product", "FFB-eq Multiplier\n(t FFB / t prod)",
        "Track B 25yr:\nBiomass + DOM +\nmineral SOC\n(t CO2e/t)",
        "Track B 25yr:\nDrained organic\nsoil (peat)\n(t CO2e/t)",
        "Track B 25yr:\nPrimary Total\nCOC\n(t CO2e/t)",
        "Track B 25yr:\nSEA Subsidence\nPeat (63.15)\n(t CO2e/t)",
        "Track B 25yr:\nTM-only\nBasis\n(t CO2e/t)",
        "Track B 20yr:\nLCL Sensitivity\n(AnP=20)\n(t CO2e/t)",
        "Track B 30yr:\nWRI Sensitivity\n(AnP=30)\n(t CO2e/t)",
        "Track A 4%:\nSearchinger +\nIPCC Peat\n(t CO2e/t)",
        "FAME Intensity:\nTrack B 25yr\n(g CO2e/MJ)",
        "Searchinger (2018)\nGlobal Benchmark\n(t CO2e/t or g/MJ)",
    ]
    n_pcols = len(prod_headers)
    style_banner(ws_prod, 1, n_pcols, "Indonesia National Production-Weighted Oil Palm COC: All 11 Products × 4 Allocation Tracks (100% Live Formulas)", is_title=True)
    ws_prod.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_pcols)
    ws_prod["A2"].value = "Every factor links dynamically to Summary_National_Provinces (2020–2024 5-year MA FFB COC) and Parameters_and_Allocation (4-track multipliers). Pool 1 + Pool 2 = Total."
    ws_prod["A2"].font = F_SUBTITLE; ws_prod["A2"].alignment = AL_LEFT
    ws_prod.row_dimensions[2].height = 18

    for ci, h in enumerate(prod_headers, 1):
        c = ws_prod.cell(row=3, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    ws_prod.row_dimensions[3].height = 54

    s18_bench = {
        "FFB": 2.1735, "CPO": 9.2794, "PKO": 9.2794, "PKM": 4.3446, "FAME": 250.0,
    }
    track_cols = [
        ("1. Economic (Primary — PACT v3.0)", "B"),
        ("2. Hybrid (Econ -> Energy FAME)", "C"),
        ("3. Full-Chain Energy (LHV)", "D"),
        ("4. Full-Chain Mass", "E"),
    ]
    prod_list = [
        ("FFB", 47), ("CPO", 48), ("PKO", 49), ("PKM", 50), ("PKS", 51),
        ("RBDPO", 52), ("PFAD", 53), ("RBDPKO", 54), ("PKFAD", 55),
        ("FAME", 56), ("Crude_Glycerine", 57),
    ]

    rp = 4
    for t_idx, (t_lbl, t_col) in enumerate(track_cols):
        for p_idx, (pname, m_row) in enumerate(prod_list):
            ws_prod.cell(row=rp, column=1, value=t_lbl).font = F_BOLD if t_idx == 0 else F_TEXT
            ws_prod.cell(row=rp, column=1).alignment = AL_LEFT
            ws_prod.cell(row=rp, column=2, value=pname).font = F_BOLD
            ws_prod.cell(row=rp, column=2).alignment = AL_LEFT

            # Live multiplier link
            c_m = ws_prod.cell(row=rp, column=3, value=f"={P_NAME}!{t_col}{m_row}")
            c_m.font = F_LINK; c_m.number_format = FMT_DEC4; c_m.alignment = AL_RIGHT

            # Pool 1 (Biomass+DOM+min SOC) = (M42*1e6/I42) * Mult
            c_p1 = ws_prod.cell(row=rp, column=4, value=f"=({S_NAME}!$M$42*1000000/{S_NAME}!$I$42)*C{rp}")
            # Pool 2 (Drained organic soil IPCC) = (N42*1e6/I42) * Mult
            c_p2 = ws_prod.cell(row=rp, column=5, value=f"=({S_NAME}!$N$42*1000000/{S_NAME}!$I$42)*C{rp}")
            # Total Track B 25yr Primary = Pool 1 + Pool 2
            c_tot = ws_prod.cell(row=rp, column=6, value=f"=D{rp}+E{rp}")
            # Track B 25yr Hooijer (2012) Peat
            c_hp = ws_prod.cell(row=rp, column=7, value=f"=(({K_NAME}!$BC${r_ktot}+{K_NAME}!$BE${r_ktot})/{S_NAME}!$I$42)*C{rp}")
            # Track B 25yr TM-only
            c_tm = ws_prod.cell(row=rp, column=8, value=f"=({K_NAME}!$BG${r_ktot}/{S_NAME}!$I$42)*C{rp}")
            # Track B 20yr (Pool 1 * 25/20 + Pool 2 — peat NEVER scaled by AnP!)
            c_20 = ws_prod.cell(row=rp, column=9, value=f"=D{rp}*({P_NAME}!$C$6/{P_NAME}!$C$7)+E{rp}")
            # Track B 30yr (Pool 1 * 25/30 + Pool 2 — peat NEVER scaled by AnP!)
            c_30 = ws_prod.cell(row=rp, column=10, value=f"=D{rp}*({P_NAME}!$C$6/{P_NAME}!$C$8)+E{rp}")
            # Track A 4% IPCC Peat
            c_ta = ws_prod.cell(row=rp, column=11, value=f"={S_NAME}!$W$42*C{rp}")
            # FAME g CO2e/MJ
            c_mj = ws_prod.cell(row=rp, column=12, value=f"=F{rp}*1000/{P_NAME}!$C$16" if pname == "FAME" else "")
            # Searchinger global benchmark
            bval = s18_bench.get(pname, "")
            c_bm = ws_prod.cell(row=rp, column=13, value=bval)

            for ci, cell, fn, nf in [
                (4, c_p1, F_LINK, FMT_DEC3), (5, c_p2, F_LINK, FMT_DEC3),
                (6, c_tot, F_BOLD, FMT_DEC3), (7, c_hp, F_LINK, FMT_DEC3),
                (8, c_tm, F_LINK, FMT_DEC3), (9, c_20, F_LINK, FMT_DEC3),
                (10, c_30, F_LINK, FMT_DEC3), (11, c_ta, F_LINK, FMT_DEC3),
                (12, c_mj, F_BOLD_LINK if pname == "FAME" else F_TEXT, FMT_DEC1),
                (13, c_bm, F_INPUT, FMT_DEC1 if pname == "FAME" else FMT_DEC3),
            ]:
                cell.font = fn; cell.number_format = nf; cell.alignment = AL_RIGHT

            for ci in range(1, n_pcols + 1):
                ws_prod.cell(row=rp, column=ci).border = BDR_CELL
                if t_idx % 2 == 1:
                    ws_prod.cell(row=rp, column=ci).fill = FILL_ZEBRA
                if pname in ("CPO", "FAME") and t_idx == 0:
                    ws_prod.cell(row=rp, column=ci).fill = FILL_PASS
            ws_prod.row_dimensions[rp].height = 19
            rp += 1

    ws_prod.freeze_panes = "C4"
    set_col_widths(ws_prod, {
        1: 31, 2: 18, 3: 17, 4: 20, 5: 18,
        **{c: 17 for c in range(6, 13)},
        13: 20,
    })
    configure_print(ws_prod, landscape=True, title_rows="1:3", fit_h=1)

    # =========================================================================
    # SHEET 6: Kabupaten_11Products_Econ (253 Producing Kabupatens × 11 Products, Live!)
    # =========================================================================
    ws_kprod = wb.create_sheet("Kabupaten_11Products_Econ")
    kp_headers = [
        "Kab Code", "Province", "Kabupaten / Kota", "Peat Share", "5-yr FFB Yield\n(TM+TBM, t/ha)",
        "FFB\n(t CO2e/t)", "CPO\n(t CO2e/t)", "PKO\n(t CO2e/t)", "PKM\n(t CO2e/t)", "PKS\n(t CO2e/t)",
        "RBDPO\n(t CO2e/t)", "PFAD\n(t CO2e/t)", "RBDPKO\n(t CO2e/t)", "PKFAD\n(t CO2e/t)",
        "FAME\n(t CO2e/t)", "Crude Glycerine\n(t CO2e/t)", "FAME\n(g CO2e/MJ)",
    ]
    n_kpcols = len(kp_headers)
    style_banner(ws_kprod, 1, n_kpcols, "All 253 Oil-Palm-Producing Kabupatens × 11 Products — Primary Economic Track (Track B 25-Yr, 2020–2024 5-Yr MA, Live Formulas)", is_title=True)
    ws_kprod.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_kpcols)
    ws_kprod["A2"].value = "Every product column links dynamically to Kabupaten_514_Master FFB COC (col AV) × Parameters_and_Allocation Economic multipliers (B47:B57)."
    ws_kprod["A2"].font = F_SUBTITLE; ws_kprod["A2"].alignment = AL_LEFT
    ws_kprod.row_dimensions[2].height = 18

    for ci, h in enumerate(kp_headers, 1):
        c = ws_kprod.cell(row=3, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    ws_kprod.row_dimensions[3].height = 30

    rkp = 4
    for idx, row in enumerate(master_rows):
        if int(row["is_palm_producing"]) != 1:
            continue
        k_row = r_start_k + idx
        ws_kprod.cell(row=rkp, column=1, value=f"={K_NAME}!B{k_row}").alignment = AL_CENTER
        ws_kprod.cell(row=rkp, column=2, value=f"={K_NAME}!C{k_row}").alignment = AL_LEFT
        ws_kprod.cell(row=rkp, column=3, value=f"={K_NAME}!D{k_row}").alignment = AL_LEFT
        c_ps = ws_kprod.cell(row=rkp, column=4, value=f"={K_NAME}!AB{k_row}"); c_ps.number_format = FMT_PCT2; c_ps.alignment = AL_RIGHT
        c_yd = ws_kprod.cell(row=rkp, column=5, value=f"={K_NAME}!AD{k_row}"); c_yd.number_format = FMT_DEC2; c_yd.alignment = AL_RIGHT
        for pi, m_row in enumerate(range(47, 58)):
            ci = 6 + pi
            c = ws_kprod.cell(row=rkp, column=ci, value=f"={K_NAME}!AV{k_row}*{P_NAME}!$B${m_row}")
            c.number_format = FMT_DEC3; c.alignment = AL_RIGHT
        c_fmj = ws_kprod.cell(row=rkp, column=17, value=f"=O{rkp}*1000/{P_NAME}!$C$16")
        c_fmj.number_format = FMT_DEC1; c_fmj.alignment = AL_RIGHT
        for ci in range(1, n_kpcols + 1):
            ws_kprod.cell(row=rkp, column=ci).font = F_LINK if ci <= 16 else F_FORMULA
            ws_kprod.cell(row=rkp, column=ci).border = BDR_CELL
            if rkp % 2 == 1:
                ws_kprod.cell(row=rkp, column=ci).fill = FILL_ZEBRA
        ws_kprod.row_dimensions[rkp].height = 18
        rkp += 1

    ws_kprod.freeze_panes = "D4"
    set_col_widths(ws_kprod, {1: 10, 2: 24, 3: 28, 4: 11, 5: 14, **{c: 13 for c in range(6, 18)}})
    configure_print(ws_kprod, landscape=True, title_rows="1:3", fit_h=0)

    # =========================================================================
    # SHEET 7: MultiYear_Yields_2016_2025 (10-Year National Series + 2025 Official FFB & OER)
    # =========================================================================
    ws_my = wb.create_sheet("MultiYear_Yields_2016_2025")
    style_banner(ws_my, 1, 10, "Indonesia 10-Year Oil Palm Area, Production & Multi-Year Moving-Average Yield Series (2016–2025 ATAP, Official BPS & Ditjenbun)", is_title=True)
    ws_my.merge_cells("A2:J2")
    ws_my["A2"].value = "Note: 2016–2017 precede the SK Mentan 833/2019 national remote-sensing reconciliation; 2018–2025 form a consistent post-reconciliation series. 2020–2024 5-yr MA is primary."
    ws_my["A2"].font = F_SUBTITLE; ws_my["A2"].alignment = AL_LEFT
    ws_my.row_dimensions[2].height = 18

    # Aggregate 2016-2025 ALL CPO + 2025 FFB by year from verified CSV
    nat_by_yr: dict[int, dict[str, Any]] = {}
    for yr in range(2016, 2026):
        sub = [r for r in panel_rows if int(r["year"]) == yr and r["status"] == "ALL" and r["unit"] == "CPO"]
        nat_by_yr[yr] = {
            "tbm": sum(float(r["tbm_ha"]) for r in sub),
            "tm": sum(float(r["tm_ha"]) for r in sub),
            "ttm": sum(float(r["ttm_ha"]) for r in sub),
            "tot": sum(float(r["total_ha"]) for r in sub),
            "cpo": sum(float(r["production_t"]) for r in sub),
            "src": sub[0]["source"] if sub else "",
        }

    style_banner(ws_my, 4, 10, "A. National Oil Palm Series (2016–2025 Final ATAP, All Producer Statuses Combined)", is_title=False)
    my_hdrs = [
        "Year", "TBM Immature\n(ha)", "TM Mature\n(ha)", "TTM/TR Damaged\n(ha)", "TM + TBM\n(ha)",
        "Total Planted\n(ha)", "CPO Production\n(t)", "Implied FFB @ 0.217\n(t)",
        "FFB Yield TM+TBM\n(t/ha/yr)", "FFB Yield TM-only\n(t/ha/yr)"
    ]
    for ci, h in enumerate(my_hdrs, 1):
        c = ws_my.cell(row=5, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    ws_my.row_dimensions[5].height = 28

    for idx, yr in enumerate(range(2016, 2026)):
        r = 6 + idx  # rows 6..15 (2020=row 10, 2024=row 14, 2025=row 15)
        d = nat_by_yr[yr]
        ws_my.cell(row=r, column=1, value=yr).alignment = AL_CENTER; ws_my.cell(row=r, column=1).font = F_BOLD
        for ci, v in [(2, d["tbm"]), (3, d["tm"]), (4, d["ttm"]), (6, d["tot"]), (7, d["cpo"])]:
            c = ws_my.cell(row=r, column=ci, value=round(v))
            c.font = F_INPUT; c.number_format = FMT_INT; c.alignment = AL_RIGHT
        ws_my.cell(row=r, column=5, value=f"=B{r}+C{r}").font = F_FORMULA
        ws_my.cell(row=r, column=5).number_format = FMT_INT; ws_my.cell(row=r, column=5).alignment = AL_RIGHT
        ws_my.cell(row=r, column=8, value=f"=G{r}/{P_NAME}!$C$15").font = F_LINK
        ws_my.cell(row=r, column=8).number_format = FMT_INT; ws_my.cell(row=r, column=8).alignment = AL_RIGHT
        ws_my.cell(row=r, column=9, value=f"=H{r}/E{r}").font = F_FORMULA
        ws_my.cell(row=r, column=9).number_format = FMT_DEC3; ws_my.cell(row=r, column=9).alignment = AL_RIGHT
        ws_my.cell(row=r, column=10, value=f"=H{r}/C{r}").font = F_FORMULA
        ws_my.cell(row=r, column=10).number_format = FMT_DEC3; ws_my.cell(row=r, column=10).alignment = AL_RIGHT
        for ci in range(1, 11):
            ws_my.cell(row=r, column=ci).border = BDR_CELL
            if 2020 <= yr <= 2024:
                ws_my.cell(row=r, column=ci).fill = FILL_ZEBRA
        ws_my.row_dimensions[r].height = 19

    # Multi-year moving-average summary rows (Rows 16-19)
    ma_specs = [
        ("5-yr Moving Average (2020–2024) — PRIMARY", 10, 14, True),
        ("3-yr Moving Average (2022–2024) — LSRG min", 12, 14, False),
        ("8-yr Post-Reconciliation Mean (2018–2025)", 8, 15, False),
        ("10-yr Full Series Mean (2016–2025)", 6, 15, False),
    ]
    for i, (lbl, r1, r2, is_pri) in enumerate(ma_specs):
        r = 16 + i
        ws_my.cell(row=r, column=1, value=lbl).alignment = AL_LEFT
        for ci in (2, 3, 4, 5, 6, 7, 8):
            cl = get_column_letter(ci)
            c = ws_my.cell(row=r, column=ci, value=f"=AVERAGE({cl}{r1}:{cl}{r2})")
            c.number_format = FMT_INT; c.alignment = AL_RIGHT
        ws_my.cell(row=r, column=9, value=f"=H{r}/E{r}").number_format = FMT_DEC3
        ws_my.cell(row=r, column=9).alignment = AL_RIGHT
        ws_my.cell(row=r, column=10, value=f"=H{r}/C{r}").number_format = FMT_DEC3
        ws_my.cell(row=r, column=10).alignment = AL_RIGHT
        for ci in range(1, 11):
            ws_my.cell(row=r, column=ci).font = F_BOLD if is_pri else F_FORMULA
            ws_my.cell(row=r, column=ci).fill = FILL_PASS if is_pri else FILL_TOT
            ws_my.cell(row=r, column=ci).border = BDR_TOT if is_pri or i == 3 else BDR_CELL
        ws_my.row_dimensions[r].height = 20

    # Section B: Official 2025 ATAP FFB & Live Implied OER Verification (Rows 21-27)
    style_banner(ws_my, 21, 10, "B. Independent OER Verification — Official BPS/Ditjenbun 2025 ATAP CPO vs Fresh Fruit Bunches (FFB)", is_title=False)
    oer_hdrs = ["Producer Status (2025 ATAP)", "TM + TBM (ha)", "TM (ha)", "Official CPO (t)", "Official FFB (t)", "Implied OER (CPO/FFB)", "vs 0.217 Default", "Official FFB Yield TM+TBM", "Official FFB Yield TM", "Source"]
    for ci, h in enumerate(oer_hdrs, 1):
        c = ws_my.cell(row=22, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    ws_my.row_dimensions[22].height = 26

    for i, (st, slbl) in enumerate([("ALL", "All Statuses (INDONESIA)"), ("PBN", "State Estates (PBN)"), ("PBS", "Private Estates (PBS)"), ("PR", "Smallholders (PR)")]):
        r = 23 + i
        sub_c = [x for x in panel_rows if int(x["year"]) == 2025 and x["status"] == st and x["unit"] == "CPO"]
        sub_f = [x for x in panel_rows if int(x["year"]) == 2025 and x["status"] == st and x["unit"] == "FFB"]
        tm25 = sum(float(x["tm_ha"]) for x in sub_c)
        tbm25 = sum(float(x["tbm_ha"]) for x in sub_c)
        cpo25 = sum(float(x["production_t"]) for x in sub_c)
        ffb25 = sum(float(x["production_t"]) for x in sub_f)
        ws_my.cell(row=r, column=1, value=slbl).font = F_BOLD if st == "ALL" else F_TEXT
        ws_my.cell(row=r, column=1).alignment = AL_LEFT
        for ci, v in [(2, round(tm25 + tbm25)), (3, round(tm25)), (4, round(cpo25)), (5, round(ffb25))]:
            c = ws_my.cell(row=r, column=ci, value=v)
            c.font = F_INPUT; c.number_format = FMT_INT; c.alignment = AL_RIGHT
        ws_my.cell(row=r, column=6, value=f"=D{r}/E{r}").number_format = FMT_DEC5 if False else "0.00000"
        ws_my.cell(row=r, column=6).font = F_BOLD if st == "ALL" else F_FORMULA; ws_my.cell(row=r, column=6).alignment = AL_RIGHT
        ws_my.cell(row=r, column=7, value=f"=(F{r}-{P_NAME}!$C$15)/{P_NAME}!$C$15").number_format = "+0.00%;-0.00%"
        ws_my.cell(row=r, column=7).font = F_LINK; ws_my.cell(row=r, column=7).alignment = AL_RIGHT
        ws_my.cell(row=r, column=8, value=f"=E{r}/B{r}").number_format = FMT_DEC3
        ws_my.cell(row=r, column=8).font = F_FORMULA; ws_my.cell(row=r, column=8).alignment = AL_RIGHT
        ws_my.cell(row=r, column=9, value=f"=E{r}/C{r}").number_format = FMT_DEC3
        ws_my.cell(row=r, column=9).font = F_FORMULA; ws_my.cell(row=r, column=9).alignment = AL_RIGHT
        ws_my.cell(row=r, column=10, value="BPS 2025 / SK 188/2026").font = F_TEXT; ws_my.cell(row=r, column=10).alignment = AL_LEFT
        for ci in range(1, 11):
            ws_my.cell(row=r, column=ci).border = BDR_TOT if st == "ALL" else BDR_CELL
            if st == "ALL":
                ws_my.cell(row=r, column=ci).fill = FILL_TOT
        ws_my.row_dimensions[r].height = 19

    set_col_widths(ws_my, {1: 40, 2: 16, 3: 16, 4: 16, 5: 16, 6: 16, 7: 16, 8: 18, 9: 17, 10: 22})
    configure_print(ws_my, landscape=True, title_rows="1:2", fit_h=1)

    # =========================================================================
    # SHEET 8: Checks (ALL LIVE BOOLEAN ASSERTIONS — MUST ALL BE TRUE!)
    # =========================================================================
    ws_chk = wb.create_sheet("Checks")
    style_banner(ws_chk, 1, 6, "Automated Live-Formula Verification & Reconciliation Checks (Every Assertion Must Evaluate to TRUE)", is_title=True)
    chk_hdrs = ["Check ID", "Category", "Verification Assertion", "Observed Value", "Target / Tolerance", "Pass (TRUE)"]
    for ci, h in enumerate(chk_hdrs, 1):
        c = ws_chk.cell(row=3, column=ci, value=h)
        c.font = F_HDR; c.fill = FILL_HDR; c.alignment = AL_HDR; c.border = BDR_HDR
    ws_chk.row_dimensions[3].height = 24

    M_NAME = "MultiYear_Yields_2016_2025"
    PR_NAME = "Products_National_4Tracks"

    checks = [
        ("CHK-01", "Coverage", "Total administrative units in Kabupaten_514_Master equals 514", f"=COUNTA({K_NAME}!B{r_start_k}:B{r_end_k})", "= 514", f"=D4=514"),
        ("CHK-02", "Coverage", "Producing kabupatens in Summary_National_Provinces equals Master total (253)", f"={S_NAME}!D42", f"={K_NAME}!H{r_ktot}", f"=D5=E5"),
        ("CHK-03", "Conservation", "Economic track Gate 1 (Mill+KCP) land-COC conservation = 1.000000", f"={P_NAME}!B58", "1.0 ± 1e-9", "=ABS(D6-1)<1E-9"),
        ("CHK-04", "Conservation", "Economic track Gate 2 (Refineries) land-COC conservation = 1.000000", f"={P_NAME}!B59", "1.0 ± 1e-9", "=ABS(D7-1)<1E-9"),
        ("CHK-05", "Conservation", "Economic track Gate 3 (Biodiesel) land-COC conservation = 1.000000", f"={P_NAME}!B60", "1.0 ± 1e-9", "=ABS(D8-1)<1E-9"),
        ("CHK-06", "Conservation", "Hybrid track Gate 3 (Biodiesel) land-COC conservation = 1.000000", f"={P_NAME}!C60", "1.0 ± 1e-9", "=ABS(D9-1)<1E-9"),
        ("CHK-07", "Conservation", "Full-Chain Energy Gate 3 (Biodiesel) land-COC conservation = 1.000000", f"={P_NAME}!D60", "1.0 ± 1e-9", "=ABS(D10-1)<1E-9"),
        ("CHK-08", "Conservation", "Full-Chain Mass Gate 3 (Biodiesel) land-COC conservation = 1.000000", f"={P_NAME}!E60", "1.0 ± 1e-9", "=ABS(D11-1)<1E-9"),
        ("CHK-09", "PACT Screening", "All 4 processing boundaries exceed PACT v3.0 5:1 economic-allocation threshold", f"=MIN({P_NAME}!I34,{P_NAME}!I37,{P_NAME}!I40,{P_NAME}!I43)", "> 5.0", "=D12>5"),
        ("CHK-10", "Reconciliation", "Summary_National_Provinces 5-yr TM matches Kabupaten_514_Master exact total", f"={S_NAME}!E42-{K_NAME}!V{r_ktot}", "|diff| < 1 ha", "=ABS(D13)<1"),
        ("CHK-11", "Reconciliation", "Summary_National_Provinces 5-yr TM+TBM matches Kabupaten_514_Master exact total", f"={S_NAME}!G42-{K_NAME}!X{r_ktot}", "|diff| < 1 ha", "=ABS(D14)<1"),
        ("CHK-12", "Reconciliation", "Summary_National_Provinces 5-yr CPO matches Kabupaten_514_Master exact total", f"={S_NAME}!H42-{K_NAME}!Z{r_ktot}", "|diff| < 1 t", "=ABS(D15)<1"),
        ("CHK-13", "Reconciliation", "National 5-yr CPO reconciles against official 2020–2024 BPS 5-yr mean", f"={S_NAME}!H42-{M_NAME}!G16", "|diff| < 5 t", "=ABS(D16)<5"),
        ("CHK-14", "Reconciliation", "National 5-yr TM reconciles against official 2020–2024 BPS 5-yr mean", f"={S_NAME}!E42-{M_NAME}!C16", "|diff| < 5 ha", "=ABS(D17)<5"),
        ("CHK-15", "Pool Additivity", "National LU_COC: Biomass+DOM+min SOC + Drained organic soil == Total COC", f"={S_NAME}!M42+{S_NAME}!N42-{S_NAME}!O42", "|diff| < 1e-6", "=ABS(D18)<1E-6"),
        ("CHK-16", "Pool Additivity", "National per-ha COC: Pool 1 + Pool 2 == Total COC", f"={S_NAME}!Q42+{S_NAME}!R42-{S_NAME}!S42", "|diff| < 1e-6", "=ABS(D19)<1E-6"),
        ("CHK-17", "Pool Additivity", "Products_National_4Tracks Econ CPO: Pool 1 + Pool 2 == Total COC", f"={PR_NAME}!D5+{PR_NAME}!E5-{PR_NAME}!F5", "|diff| < 1e-9", "=ABS(D20)<1E-9"),
        ("CHK-18", "Cross-Sheet", "Summary Econ CPO equals Products_National_4Tracks Econ CPO", f"={S_NAME}!X42-{PR_NAME}!F5", "|diff| < 1e-6", "=ABS(D21)<1E-6"),
        ("CHK-19", "Cross-Sheet", "Summary Econ FAME (g/MJ) equals Products_National_4Tracks Econ FAME (g/MJ)", f"={S_NAME}!AD42-{PR_NAME}!L13", "|diff| < 1e-6", "=ABS(D22)<1E-6"),
        ("CHK-20", "Cross-Sheet", "Summary Hybrid FAME (g/MJ) equals Products_National_4Tracks Hybrid FAME (g/MJ)", f"={S_NAME}!AE42-{PR_NAME}!L24", "|diff| < 1e-6", "=ABS(D23)<1E-6"),
        ("CHK-21", "Cross-Sheet", "Summary Full-Energy FAME (g/MJ) equals Products_National_4Tracks Energy FAME", f"={S_NAME}!AF42-{PR_NAME}!L35", "|diff| < 1e-6", "=ABS(D24)<1E-6"),
        ("CHK-22", "Cross-Sheet", "Summary Full-Mass FAME (g/MJ) equals Products_National_4Tracks Mass FAME", f"={S_NAME}!AG42-{PR_NAME}!L46", "|diff| < 1e-6", "=ABS(D25)<1E-6"),
        ("CHK-23", "Peat Horizon Rule", "20-yr vs 25-yr sensitivity scales Pool 1 only (Pool 2 drained organic soil invariant)", f"=({PR_NAME}!I5-{PR_NAME}!E5)/{PR_NAME}!D5-({P_NAME}!C6/{P_NAME}!C7)", "|diff| < 1e-9", "=ABS(D26)<1E-9"),
        ("CHK-24", "OER Empirical", "2025 official BPS/Ditjenbun national implied OER is within 2% of 0.217 default", f"=ABS({M_NAME}!G23)", "< 0.02 (2%)", "=D27<0.02"),
        ("CHK-25", "Kabupaten Table", "Kabupaten_11Products_Econ row count equals 253 producing kabupatens", f"=COUNTA(Kabupaten_11Products_Econ!A4:A256)", "= 253", "=D28=253"),
        ("CHK-26", "Parameter Link", "Single-source OER: Stage 1 CPO mass yield B30 equals OER parameter C15", f"={P_NAME}!B30-{P_NAME}!C15", "|diff| < 1e-12", "=ABS(D29)<1E-12"),
        ("CHK-27", "Parameter Link", "Single-source FAME LHV: Stage 3 FAME LHV D41 equals LHV_FAME parameter C16", f"={P_NAME}!D41-{P_NAME}!C16", "|diff| < 1e-12", "=ABS(D30)<1E-12"),
    ]
    for i, (cid, cat, desc, f_obs, tgt, f_pass) in enumerate(checks):
        r = 4 + i
        ws_chk.cell(row=r, column=1, value=cid).alignment = AL_CENTER; ws_chk.cell(row=r, column=1).font = F_BOLD
        ws_chk.cell(row=r, column=2, value=cat).alignment = AL_LEFT; ws_chk.cell(row=r, column=2).font = F_TEXT
        ws_chk.cell(row=r, column=3, value=desc).alignment = AL_LEFT_WRAP; ws_chk.cell(row=r, column=3).font = F_TEXT
        co = ws_chk.cell(row=r, column=4, value=f_obs); co.font = F_LINK; co.alignment = AL_RIGHT
        co.number_format = FMT_DEC6 if "Conservation" in cat or "Additivity" in cat or "Cross-Sheet" in cat or "Peat" in cat or "Link" in cat else FMT_DEC4
        ct = ws_chk.cell(row=r, column=5, value=tgt); ct.font = F_TEXT; ct.alignment = AL_CENTER
        cp = ws_chk.cell(row=r, column=6, value=f_pass); cp.font = F_BOLD; cp.alignment = AL_CENTER; cp.fill = FILL_PASS
        for ci in range(1, 7):
            ws_chk.cell(row=r, column=ci).border = BDR_CELL
        ws_chk.row_dimensions[r].height = max(20, math.ceil(len(desc) / 76) * 15 + 4)

    # Master Rollup Check (Row 31)
    r_mchk = 4 + len(checks)
    ws_chk.merge_cells(start_row=r_mchk, start_column=1, end_row=r_mchk, end_column=5)
    ws_chk.cell(row=r_mchk, column=1, value="MASTER GATE — ALL 27 AUTOMATED VERIFICATION CHECKS PASS").font = F_BOLD
    ws_chk.cell(row=r_mchk, column=1).alignment = AL_LEFT
    c_all = ws_chk.cell(row=r_mchk, column=6, value=f"=AND(F4:F{r_mchk-1})")
    c_all.font = F_BOLD; c_all.alignment = AL_CENTER; c_all.fill = FILL_PASS
    for ci in range(1, 7):
        ws_chk.cell(row=r_mchk, column=ci).fill = FILL_PASS
        ws_chk.cell(row=r_mchk, column=ci).border = BDR_TOT
    ws_chk.row_dimensions[r_mchk].height = 24

    set_col_widths(ws_chk, {1: 12, 2: 18, 3: 78, 4: 18, 5: 18, 6: 14})
    configure_print(ws_chk, landscape=True, title_rows="1:3", fit_h=1)

    raw_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(raw_path)
    print(f"Saved raw openpyxl workbook -> {raw_path}")


def find_soffice(explicit: str | None) -> str:
    if explicit:
        return explicit
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    for cand in ("/usr/bin/soffice", "/usr/local/bin/soffice"):
        if Path(cand).exists():
            return cand
    raise FileNotFoundError("LibreOffice 'soffice' binary not found. Pass --soffice PATH.")


def recalculate_and_verify(raw_path: Path, deliverable_path: Path, work_dir: Path, soffice_bin: str) -> None:
    lo_profile = work_dir / "lo-profile"
    recalc_dir = work_dir / "recalc"
    lo_profile.mkdir(parents=True, exist_ok=True)
    recalc_dir.mkdir(parents=True, exist_ok=True)

    cmd = [
        soffice_bin,
        f"-env:UserInstallation=file://{lo_profile}",
        "--headless", "--convert-to", "xlsx",
        "--outdir", str(recalc_dir),
        str(raw_path),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, check=True)
    recalc_file = recalc_dir / raw_path.name
    assert recalc_file.exists(), f"LibreOffice did not produce {recalc_file}: {res.stderr}"

    deliverable_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(recalc_file, deliverable_path)
    print(f"Delivered LibreOffice-recalculated workbook -> {deliverable_path} ({deliverable_path.stat().st_size:,} bytes)")

    wb_f = openpyxl.load_workbook(deliverable_path, data_only=False)
    wb_v = openpyxl.load_workbook(deliverable_path, data_only=True)

    n_formulas = 0
    n_errors = 0
    n_missing_cache = 0
    error_cells: list[str] = []

    for sname in wb_f.sheetnames:
        wsf = wb_f[sname]
        wsv = wb_v[sname]
        for row_f, row_v in zip(wsf.iter_rows(), wsv.iter_rows()):
            for cf, cv in zip(row_f, row_v):
                if isinstance(cf.value, str) and cf.value.startswith("="):
                    n_formulas += 1
                    if cv.value is None:
                        n_missing_cache += 1
                        if len(error_cells) < 20:
                            error_cells.append(f"{sname}!{cf.coordinate}: MISSING CACHE (formula={cf.value[:60]})")
                if cv.data_type == "e" or (isinstance(cv.value, str) and cv.value.startswith("#")):
                    n_errors += 1
                    if len(error_cells) < 20:
                        error_cells.append(f"{sname}!{cf.coordinate}: ERROR={cv.value} (formula={cf.value})")

    ws_chk = wb_v["Checks"]
    chk_results = []
    for r in range(4, 32):
        cid = ws_chk.cell(row=r, column=1).value
        obs = ws_chk.cell(row=r, column=4).value
        passed = ws_chk.cell(row=r, column=6).value
        chk_results.append((cid, obs, passed))

    with open(OUT_DIR / "indonesia_province_38_national_coc_summary.csv", encoding="utf-8") as f:
        nat_csv = [r for r in csv.DictReader(f) if r["province_geocode"] == "00"][0]
    ws_s = wb_v["Summary_National_Provinces"]
    csv_comparisons = [
        ("National TM+TBM (ha)", ws_s["G42"].value, float(nat_csv["total_tm_tbm_ha"]), 2.0),
        ("National CPO (t)", ws_s["H42"].value, float(nat_csv["total_cpo_t"]), 2.0),
        ("National Yield TM+TBM", ws_s["K42"].value, float(nat_csv["yield_ffb_5yr_tm_tbm_t_ha"]), 0.002),
        ("National LU_COC Track B (Mt)", ws_s["O42"].value, float(nat_csv["lu_coc_trackB_25yr_primary_total_mtco2_yr"]), 0.005),
        ("National Per-ha Track B", ws_s["S42"].value, float(nat_csv["coc_ha_trackB_25yr_primary_total_tco2_ha_yr"]), 0.005),
        ("National CPO Econ Track B", ws_s["X42"].value, float(nat_csv["coc_cpo_econ_tb25_primary_tco2e_t"]), 0.005),
        ("National CPO Econ Track A", ws_s["AA42"].value, float(nat_csv["coc_cpo_econ_ta4_ipcc_tco2e_t"]), 0.005),
        ("National FAME Econ (g/MJ)", ws_s["AD42"].value, float(nat_csv["coc_fame_econ_tb25_primary_gco2e_mj"]), 0.15),
    ]

    # Full 253 x 11 = 2,783 district-product parity check against long CSV
    prod_order = ["FFB", "CPO", "PKO", "PKM", "PKS", "RBDPO", "PFAD", "RBDPKO", "PKFAD", "FAME", "Crude_Glycerine"]
    with open(OUT_DIR / "indonesia_kabupaten_514_coc_products_long.csv", encoding="utf-8") as f:
        econ_csv_map = {
            (r["kabupaten_geocode"], r["product"]): float(r["coc_trackB_25yr_primary_total_tco2e_t"])
            for r in csv.DictReader(f)
            if r["allocation_track"] == "economic"
        }
    ws_kp = wb_v["Kabupaten_11Products_Econ"]
    max_dp_rel = 0.0
    max_dp_abs = 0.0
    max_dp_cell = ""
    checked_dp = 0
    for r in range(4, 257):
        kcode = str(ws_kp.cell(row=r, column=1).value)
        for pi, pname in enumerate(prod_order):
            xv = float(ws_kp.cell(row=r, column=6 + pi).value)
            cv = econ_csv_map[(kcode, pname)]
            ad = abs(xv - cv)
            rd = ad / max(abs(cv), 1e-12)
            checked_dp += 1
            if rd > max_dp_rel:
                max_dp_rel = rd
                max_dp_abs = ad
                max_dp_cell = f"{kcode}/{pname} (xlsx={xv:.6f}, csv={cv:.4f})"

    print(f"\n=== DELIVERED WORKBOOK AUDIT ({deliverable_path.name}) ===")
    print(f"  Sheets             : {len(wb_f.sheetnames)} ({', '.join(wb_f.sheetnames)})")
    print(f"  Total live formulas: {n_formulas:,}")
    print(f"  Error cells        : {n_errors}")
    print(f"  Missing caches     : {n_missing_cache}")
    if error_cells:
        for ec in error_cells:
            print(f"    !! {ec}")
    all_true = all(passed is True for _, _, passed in chk_results)
    print(f"  Checks TRUE        : {sum(1 for _, _, p in chk_results if p is True)}/{len(chk_results)}")
    parity_ok = True
    for lbl, xv, cv, tol in csv_comparisons:
        diff = abs(float(xv) - cv)
        ok = diff <= tol
        if not ok:
            parity_ok = False
        print(f"    {lbl:<32}: xlsx={float(xv):>14.4f} | csv={cv:>14.4f} | diff={diff:.6f} [{'OK' if ok else 'FAIL'}]")
    print(f"  District x Product : {checked_dp:,} cells checked | max rel diff = {max_dp_rel:.6%} (abs={max_dp_abs:.6f} at {max_dp_cell})")

    assert n_errors == 0, f"Found {n_errors} Excel error cells!"
    assert n_missing_cache == 0, f"Found {n_missing_cache} missing formula caches!"
    assert all_true, "One or more Checks assertions did not evaluate to TRUE!"
    assert parity_ok, "Independent CSV parity check failed!"
    assert checked_dp == 2783 and max_dp_rel < 0.0005, f"District-product parity failed: max rel={max_dp_rel:.6%} at {max_dp_cell}"
    print("\nALL WORKBOOK AUDIT GATES PASSED (0 errors, 0 missing caches, 27/27 Checks + Master TRUE, 2,783-cell CSV parity verified).")


def perturbation_test(raw_path: Path, deliverable_path: Path, work_dir: Path, soffice_bin: str) -> None:
    """Run three dynamic perturbation probes on disposable copies via LibreOffice:
    1) AnP: 25 -> 20 yr (Pool 1 x 1.25, Pool 2 invariant)
    2) OER: 0.217 -> 2025 BPS implied 47,236,624/219,884,298 (B30 follows C15, CPO -> ~9.2973, Checks TRUE)
    3) LHV_FAME: 37.0 -> 38.0 MJ/kg (D41 follows C16, FAME g/MJ & Energy track update, Checks TRUE)
    """
    wb_base = openpyxl.load_workbook(deliverable_path, data_only=True)

    def run_probe(tag: str, mutator: Any) -> openpyxl.Workbook:
        wb = openpyxl.load_workbook(raw_path)
        mutator(wb)
        p_in = work_dir / f"pert_{tag}.xlsx"
        p_out = work_dir / f"pert_out_{tag}"
        p_prof = work_dir / f"lo-prof-{tag}"
        p_out.mkdir(parents=True, exist_ok=True)
        p_prof.mkdir(parents=True, exist_ok=True)
        wb.save(p_in)
        subprocess.run(
            [soffice_bin, f"-env:UserInstallation=file://{p_prof}",
             "--headless", "--convert-to", "xlsx", "--outdir", str(p_out), str(p_in)],
            capture_output=True, text=True, check=True,
        )
        return openpyxl.load_workbook(p_out / p_in.name, data_only=True)

    # Probe 1: AnP 25 -> 20 yr
    wb_anp = run_probe("anp20", lambda wb: setattr(wb["Parameters_and_Allocation"]["C6"], "value", 20))
    p1_base = float(wb_base["Summary_National_Provinces"]["M42"].value)
    p1_pert = float(wb_anp["Summary_National_Provinces"]["M42"].value)
    p2_base = float(wb_base["Summary_National_Provinces"]["N42"].value)
    p2_pert = float(wb_anp["Summary_National_Provinces"]["N42"].value)
    ratio_p1 = p1_pert / p1_base
    ratio_p2 = p2_pert / p2_base
    print("\n=== DYNAMIC PERTURBATION PROBE 1 (AnP: 25 -> 20 yr) ===")
    print(f"  Pool 1 (Biomass+DOM+min SOC) LU_COC: {p1_base:.3f} -> {p1_pert:.3f} Mt/yr (ratio={ratio_p1:.6f}, expected=1.250000)")
    print(f"  Pool 2 (Drained organic soil peat) : {p2_base:.3f} -> {p2_pert:.3f} Mt/yr (ratio={ratio_p2:.6f}, expected=1.000000)")
    assert abs(ratio_p1 - 1.25) < 1e-6, f"Pool 1 perturbation ratio mismatch: {ratio_p1}"
    assert abs(ratio_p2 - 1.00) < 1e-9, f"Pool 2 should be invariant to AnP: {ratio_p2}"

    # Probe 2: OER 0.217 -> 47236624 / 219884298 (2025 official BPS/Ditjenbun ratio)
    oer_2025 = 47236624.0 / 219884298.0
    wb_oer = run_probe("oer2025", lambda wb: setattr(wb["Parameters_and_Allocation"]["C15"], "value", oer_2025))
    b30_oer = float(wb_oer["Parameters_and_Allocation"]["B30"].value)
    cpo_base = float(wb_base["Summary_National_Provinces"]["X42"].value)
    cpo_oer = float(wb_oer["Summary_National_Provinces"]["X42"].value)
    gate_oer = wb_oer["Checks"]["F31"].value
    print("\n=== DYNAMIC PERTURBATION PROBE 2 (OER: 0.217 -> 2025 BPS 0.214825) ===")
    print(f"  Stage 1 CPO yield B30 synced to C15: {b30_oer:.6f} (target={oer_2025:.6f})")
    print(f"  National Econ CPO COC              : {cpo_base:.4f} -> {cpo_oer:.4f} t CO2e/t (expected ~9.2973)")
    print(f"  Checks Master Gate F31             : {gate_oer}")
    assert abs(b30_oer - oer_2025) < 1e-9, f"B30 did not follow C15: {b30_oer} vs {oer_2025}"
    assert abs(cpo_oer - 9.2973) < 0.001, f"OER-perturbed CPO unexpected: {cpo_oer}"
    assert gate_oer is True, f"Checks Master Gate failed under OER probe: {gate_oer}"

    # Probe 3: LHV_FAME 37.0 -> 38.0 MJ/kg
    wb_lhv = run_probe("lhv38", lambda wb: setattr(wb["Parameters_and_Allocation"]["C16"], "value", 38.0))
    d41_lhv = float(wb_lhv["Parameters_and_Allocation"]["D41"].value)
    fmj_base = float(wb_base["Summary_National_Provinces"]["AD42"].value)
    fmj_lhv = float(wb_lhv["Summary_National_Provinces"]["AD42"].value)
    efame_base = float(wb_base["Products_National_4Tracks"]["F35"].value)
    efame_lhv = float(wb_lhv["Products_National_4Tracks"]["F35"].value)
    gate_lhv = wb_lhv["Checks"]["F31"].value
    print("\n=== DYNAMIC PERTURBATION PROBE 3 (LHV_FAME: 37.0 -> 38.0 MJ/kg) ===")
    print(f"  Stage 3 FAME LHV D41 synced to C16 : {d41_lhv:.2f}")
    print(f"  National Econ FAME (g CO2e/MJ)     : {fmj_base:.2f} -> {fmj_lhv:.2f} (ratio={fmj_lhv/fmj_base:.6f}, expected={37.0/38.0:.6f})")
    print(f"  Full-Energy FAME (t CO2e/t)        : {efame_base:.4f} -> {efame_lhv:.4f}")
    print(f"  Checks Master Gate F31             : {gate_lhv}")
    assert abs(d41_lhv - 38.0) < 1e-9, f"D41 did not follow C16: {d41_lhv}"
    assert abs((fmj_lhv / fmj_base) - (37.0 / 38.0)) < 1e-6, "Econ FAME g/MJ ratio mismatch"
    assert efame_lhv > efame_base, "Full-Energy FAME per-t COC should increase when FAME LHV rises"
    assert gate_lhv is True, f"Checks Master Gate failed under LHV probe: {gate_lhv}"
    print("  ALL 3 PERTURBATION PROBES PASSED.")


def main() -> None:
    ap = argparse.ArgumentParser(description="Build and LibreOffice-verify the 8-sheet live-formula COC workbook.")
    ap.add_argument("--soffice", type=str, default=None, help="Path to LibreOffice soffice executable")
    ap.add_argument("--out-xlsx", type=Path, default=DELIVERABLE_XLSX, help="Output recalculated XLSX path")
    args = ap.parse_args()
    soffice_bin = find_soffice(args.soffice)

    with tempfile.TemporaryDirectory(prefix="idn_coc_xlsx_") as tmp_str:
        work_dir = Path(tmp_str)
        raw_path = work_dir / "Indonesia_OilPalm_Regency_COC_v1_raw.xlsx"
        build_workbook(raw_path)
        recalculate_and_verify(raw_path, args.out_xlsx, work_dir, soffice_bin)
        perturbation_test(raw_path, args.out_xlsx, work_dir, soffice_bin)


if __name__ == "__main__":
    main()
