#!/usr/bin/env python3
"""Build the national 514-kabupaten x 11-product x 4-allocation-track oil palm COC dataset.

Primary accounting track:
  - Track B: GHG Protocol LSRG v1.0 Ch. 8 Eq. 8.3-8.4 linear annualization (AnP = 25 yr),
    MoEF Second FREL (2022) island-specific primary forest native carbon stocks (AGB+BGB+DOM),
    C_prod = 60.0 t C/ha, empirical mineral SOC proxy (20.8 t C/ha on mineral fraction 1 - f_peat),
    and recurring annual drained organic soil (peat) oxidation (IPCC 2013 Wetlands Supplement
    43.34 t CO2/ha/yr primary; Southeast Asian subsidence compilation 63.15 t CO2/ha/yr on-site CO2-only sensitivity).
  - Benchmark Track A: Searchinger et al. (2018) MOESM2 Sheets 5 & 5c 100-year release schedule and
    4% discounting over t = 0..99 (with 2% and 6% sensitivities) on palm-pixel-weighted EDfig3 / mineral-only EDfig4 stocks.
  - Primary yield window: 2020-2024 five-year moving-average official ATAP statistics (TM + TBM
    primary denominator; TM-only, all-planted, 3-year 2022-2024, and 2024 single-year comparators).
  - Co-product allocation: four parallel tracks (Economic primary per WBCSD PACT v3.0, Hybrid,
    Full-Chain Energy LHV, and Full-Chain Mass) across 11 palm-chain products with exact Gate 1-3
    land-COC conservation (= 1.000000).

Usage:
  python scripts/build_national_514_coc.py [--gcsc-yield-csv PATH]
"""
from __future__ import annotations

import csv
import json
import math
import argparse
from collections import defaultdict
from pathlib import Path
from typing import Any

import yaml

ROOT = Path(__file__).resolve().parents[1]
CFG_PATH = ROOT / "config" / "parameters.yaml"
DATA_DIR = ROOT / "data" / "processed"
OUT_DIR = ROOT / "outputs"

KAB_DIT_2024_CSV = DATA_DIR / "ditjenbun_2024_kabupaten_514.csv"
KAB_PR_MY_CSV = DATA_DIR / "ditjenbun_2020_2022_2024_kabupaten_pr.csv"
PROV_MY_CSV = DATA_DIR / "bps_ditjenbun_2016_2025_provinces.csv"
SPATIAL_CSV = DATA_DIR / "national_514_spatial_overlay.csv"

PRODUCTS = [
    "FFB", "CPO", "PKO", "PKM", "PKS",
    "RBDPO", "PFAD", "RBDPKO", "PKFAD", "FAME", "Crude_Glycerine",
]

# Pre-2023 Papua split mapping (4 modern provinces formed from PAPUA and PAPUA BARAT in 2022)
PAPUA_GROUPS = {
    "PAPUA": ["PAPUA", "PAPUA SELATAN", "PAPUA TENGAH", "PAPUA PEGUNUNGAN"],
    "PAPUA BARAT": ["PAPUA BARAT", "PAPUA BARAT DAYA"],
}


def load_yaml(path: Path) -> dict[str, Any]:
    with open(path) as f:
        return yaml.safe_load(f)


def load_searchinger_5c_schedules(data_dir: Path, cfg: dict[str, Any]) -> tuple[list[float], list[float]]:
    sched_path = data_dir / cfg["track_a_searchinger_2018"]["schedule_csv"]
    bio: list[float] = []
    soil: list[float] = []
    with open(sched_path, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            bio.append(float(r["tropical_forest_biomass_release_fraction"]))
            soil.append(float(r["mineral_soil_release_fraction"]))
    horizon = int(cfg["track_a_searchinger_2018"]["horizon_years"])
    assert len(bio) == horizon and len(soil) == horizon, f"Expected {horizon}-yr schedule, got {len(bio)}/{len(soil)}"
    return bio, soil


def searchinger_biomass_min_soc_tco2_ha_yr(
    c_nat_veg: float,
    c_nat_soil1m: float,
    peat_share: float,
    cfg: dict[str, Any],
    rate: float,
    bio_schedule: list[float],
    soil_schedule: list[float],
) -> float:
    """Searchinger et al. (2018) MOESM2 Sheets 5 & 5c exact tropical-forest release schedule + discounting.

    Discounts the published 100-year release fractions (Sheet 5c B15:CW15 biomass; B23:CW23 soil)
    over t = 0..99 and divides by sum((1+d)^(-t), t=0..99) matching Sheet 5 cells D68:G68.
    Mineral SOC loss (-25% of top 1 m native soil C) is applied strictly to the mineral-soil
    fraction (1 - peat_share) so drained organic soil (peat) carries its dedicated annual
    oxidation flux without double-counting mineral SOC loss.
    """
    ta = cfg["track_a_searchinger_2018"]
    co2_c = float(cfg["constants"]["co2_to_c"])
    horizon = int(ta["horizon_years"])

    dc_veg = max(0.0, c_nat_veg - float(ta["c_prod_oil_palm_tc_ha"]))
    dc_soil = (1.0 - peat_share) * float(ta["mineral_soc_loss_fraction"]) * c_nat_soil1m

    disc = [(1.0 + rate) ** (-t) for t in range(horizon)]
    pv_bio = sum(f * df for f, df in zip(bio_schedule[:horizon], disc))
    pv_soil = sum(f * df for f, df in zip(soil_schedule[:horizon], disc))
    denom = sum(disc)
    return ((dc_veg * pv_bio + dc_soil * pv_soil) / denom) * co2_c


def compute_four_track_multipliers(cfg: dict[str, Any]) -> tuple[dict[str, dict[str, float]], dict[str, Any]]:
    """Compute exact 4-track co-product multipliers (t FFB-eq COC per t product) and verify conservation."""
    alloc = cfg["co_product_allocation"]
    m = alloc["mill_kcp_exiting_per_ffb"]
    ref = alloc["refining_mass_balance"]
    tr = alloc["transesterification_mass_balance"]
    lhv = {
        "CPO": float(alloc["lhv_mj_per_kg"]["cpo"]),
        "PKO": float(alloc["lhv_mj_per_kg"]["pko"]),
        "PKM": float(alloc["lhv_mj_per_kg"]["pkm"]),
        "PKS": float(alloc["lhv_mj_per_kg"]["pks"]),
        "RBDPO": float(alloc["lhv_mj_per_kg"]["rbdpo"]),
        "PFAD": float(alloc["lhv_mj_per_kg"]["pfad"]),
        "RBDPKO": float(alloc["lhv_mj_per_kg"]["rbdpko"]),
        "PKFAD": float(alloc["lhv_mj_per_kg"]["pkfad"]),
        "FAME": float(alloc["lhv_mj_per_kg"]["fame"]),
        "Crude_Glycerine": float(alloc["lhv_mj_per_kg"]["crude_glycerine"]),
    }

    y_cpo = float(m["oer_cpo"])
    y_pko = float(m["pko"])
    y_pkm = float(m["pkm"])
    y_pks = float(m["pks_exiting_export_floor"])

    y_rbdpo = float(ref["rbdpo_per_cpo"])
    y_pfad = float(ref["pfad_per_cpo"])
    y_rbdpko = float(ref["rbdpko_per_pko"])
    y_pkfad = float(ref["pkfad_per_pko"])

    y_fame = float(tr["fame_per_rbdpo"])
    y_glyc = float(tr["glycerine_per_rbdpo"])

    p_cfg = alloc["bps_fob_prices_usd_per_t"]
    P_s1 = {
        "CPO": float(p_cfg["stage1_mill_kcp_2020_2024"]["cpo"]),
        "PKO": float(p_cfg["stage1_mill_kcp_2020_2024"]["pko"]),
        "PKM": float(p_cfg["stage1_mill_kcp_2020_2024"]["pkm"]),
        "PKS": float(p_cfg["stage1_mill_kcp_2020_2024"]["pks"]),
    }
    P_s2a = {
        "RBDPO": float(p_cfg["stage2a_cpo_refining_2020_2022_2024"]["rbdpo"]),
        "PFAD": float(p_cfg["stage2a_cpo_refining_2020_2022_2024"]["pfad"]),
    }
    P_s2b = {
        "RBDPKO": float(p_cfg["stage2b_pko_refining_2020_2022_2024"]["rbdpko"]),
        "PKFAD": float(p_cfg["stage2b_pko_refining_2020_2022_2024"]["pkfad"]),
    }
    P_s3 = {
        "FAME": float(p_cfg["stage3_transesterification_2020_2024"]["fame"]),
        "Crude_Glycerine": float(p_cfg["stage3_transesterification_2020_2024"]["crude_glycerine"]),
    }

    s1_items = [("CPO", y_cpo), ("PKO", y_pko), ("PKM", y_pkm), ("PKS", y_pks)]
    s2a_items = [("RBDPO", y_rbdpo), ("PFAD", y_pfad)]
    s2b_items = [("RBDPKO", y_rbdpko), ("PKFAD", y_pkfad)]
    s3_items = [("FAME", y_fame), ("Crude_Glycerine", y_glyc)]
    W_mass = {k: 1.0 for k in lhv}

    def stage_calc(items: list[tuple[str, float]], weights: dict[str, float]) -> tuple[dict[str, float], dict[str, float], float]:
        vals = {k: y * weights[k] for k, y in items}
        tot = sum(vals.values())
        shares = {k: vals[k] / tot for k, y in items}
        mults = {k: shares[k] / y for k, y in items}
        ratio = max(vals.values()) / min(vals.values())
        return mults, shares, ratio

    tracks: dict[str, dict[str, float]] = {}
    audit: dict[str, Any] = {"pact_total_value_ratios": {}, "economic_stage_shares": {}, "conservation_checks": {}}

    for tname, (w1, w2a, w2b, w3) in [
        ("economic", (P_s1, P_s2a, P_s2b, P_s3)),
        ("hybrid", (P_s1, P_s2a, P_s2b, lhv)),
        ("full_chain_energy", (lhv, lhv, lhv, lhv)),
        ("full_chain_mass", (W_mass, W_mass, W_mass, W_mass)),
    ]:
        m1, sh1, r1 = stage_calc(s1_items, w1)
        m2a, sh2a, r2a = stage_calc(s2a_items, w2a)
        m2b, sh2b, r2b = stage_calc(s2b_items, w2b)
        m3, sh3, r3 = stage_calc(s3_items, w3)

        if tname == "economic":
            audit["pact_total_value_ratios"] = {
                "stage1_mill_kcp": round(r1, 4),
                "stage2a_cpo_refining": round(r2a, 4),
                "stage2b_pko_refining": round(r2b, 4),
                "stage3_transesterification": round(r3, 4),
            }
            audit["economic_stage_shares"] = {
                "stage1_mill_kcp": {k: round(v, 6) for k, v in sh1.items()},
                "stage2a_cpo_refining": {k: round(v, 6) for k, v in sh2a.items()},
                "stage2b_pko_refining": {k: round(v, 6) for k, v in sh2b.items()},
                "stage3_transesterification": {k: round(v, 6) for k, v in sh3.items()},
            }

        mult = {
            "FFB": 1.0,
            "CPO": m1["CPO"],
            "PKO": m1["PKO"],
            "PKM": m1["PKM"],
            "PKS": m1["PKS"],
            "RBDPO": m1["CPO"] * m2a["RBDPO"],
            "PFAD": m1["CPO"] * m2a["PFAD"],
            "RBDPKO": m1["PKO"] * m2b["RBDPKO"],
            "PKFAD": m1["PKO"] * m2b["PKFAD"],
            "FAME": m1["CPO"] * m2a["RBDPO"] * m3["FAME"],
            "Crude_Glycerine": m1["CPO"] * m2a["RBDPO"] * m3["Crude_Glycerine"],
        }

        c1 = sum(y * mult[k] for k, y in s1_items)
        c2 = (
            y_cpo * (y_rbdpo * mult["RBDPO"] + y_pfad * mult["PFAD"])
            + y_pko * (y_rbdpko * mult["RBDPKO"] + y_pkfad * mult["PKFAD"])
            + y_pkm * mult["PKM"]
            + y_pks * mult["PKS"]
        )
        c3 = (
            y_cpo * (y_rbdpo * (y_fame * mult["FAME"] + y_glyc * mult["Crude_Glycerine"]) + y_pfad * mult["PFAD"])
            + y_pko * (y_rbdpko * mult["RBDPKO"] + y_pkfad * mult["PKFAD"])
            + y_pkm * mult["PKM"]
            + y_pks * mult["PKS"]
        )
        assert abs(c1 - 1.0) < 1e-12 and abs(c2 - 1.0) < 1e-12 and abs(c3 - 1.0) < 1e-12, f"Conservation failed for {tname}"
        audit["conservation_checks"][tname] = {"gate1_mill": round(c1, 12), "gate2_refinery": round(c2, 12), "gate3_biodiesel": round(c3, 12)}
        tracks[tname] = mult

    audit["multipliers_ffb_eq_per_t"] = {
        t: {p: round(v, 6) for p, v in d.items()} for t, d in tracks.items()
    }
    return tracks, audit


def load_gcsc_idn_yields(gcsc_csv: Path | None) -> dict[str, float]:
    out: dict[str, float] = {}
    if gcsc_csv is None or not gcsc_csv.exists():
        return out
    with open(gcsc_csv, encoding="utf-8") as f:
        for r in csv.DictReader(f):
            if r.get("GID_0") == "IDN" and r.get("crop") == "OILP":
                gid2 = r.get("GID_2", "")
                val = r.get("yield_mt", "")
                if gid2 and val not in ("", "NA", "NaN"):
                    try:
                        out[gid2] = float(val)
                    except ValueError:
                        pass
    return out


def build_provincial_38_window_means(
    prov_panel: dict[tuple[int, str, str], dict[str, float]],
    years: list[int],
    provs_38: list[str],
) -> dict[tuple[str, str], dict[str, float]]:
    """Compute exact 38-province multi-year means for PR and IND (=PBN+PBS).

    For pre-2024 years (34 provinces), historic PAPUA and PAPUA BARAT PBN+PBS and PR totals
    are disaggregated across their 2024 successor provinces using each variable's exact 2024
    successor share (preserving 100% of national totals to machine precision).
    """
    metrics = ("tbm_ha", "tm_ha", "ttm_ha", "total_ha", "cpo_t")

    # Compute exact 2024 successor shares within Papua (4 provs) and Papua Barat (2 provs)
    papua_shares: dict[tuple[str, str, str], dict[str, float]] = {}
    for st in ("PR", "IND"):
        for parent, children in PAPUA_GROUPS.items():
            for m in metrics:
                vals_24 = {}
                for ch in children:
                    if st == "PR":
                        vals_24[ch] = prov_panel.get((2024, "PR", ch), {}).get(m, 0.0)
                    else:
                        vals_24[ch] = (
                            prov_panel.get((2024, "PBN", ch), {}).get(m, 0.0)
                            + prov_panel.get((2024, "PBS", ch), {}).get(m, 0.0)
                        )
                tot_24 = sum(vals_24.values())
                if tot_24 > 0:
                    papua_shares[(st, parent, m)] = {ch: vals_24[ch] / tot_24 for ch in children}
                else:
                    # Fallback to total_ha share, or 100% to parent
                    tot_ha_vals = {}
                    for ch in children:
                        if st == "PR":
                            tot_ha_vals[ch] = prov_panel.get((2024, "PR", ch), {}).get("total_ha", 0.0)
                        else:
                            tot_ha_vals[ch] = (
                                prov_panel.get((2024, "PBN", ch), {}).get("total_ha", 0.0)
                                + prov_panel.get((2024, "PBS", ch), {}).get("total_ha", 0.0)
                            )
                    t_h = sum(tot_ha_vals.values())
                    if t_h > 0:
                        papua_shares[(st, parent, m)] = {ch: tot_ha_vals[ch] / t_h for ch in children}
                    else:
                        papua_shares[(st, parent, m)] = {ch: (1.0 if ch == parent else 0.0) for ch in children}

    acc: dict[tuple[str, str], dict[str, float]] = {
        (st, p): {m: 0.0 for m in metrics} for st in ("PR", "IND") for p in provs_38
    }

    for yr in years:
        for st in ("PR", "IND"):
            if yr >= 2024:
                for p in provs_38:
                    for m in metrics:
                        if st == "PR":
                            v = prov_panel.get((yr, "PR", p), {}).get(m, 0.0)
                        else:
                            v = (
                                prov_panel.get((yr, "PBN", p), {}).get(m, 0.0)
                                + prov_panel.get((yr, "PBS", p), {}).get(m, 0.0)
                            )
                        acc[(st, p)][m] += v
            else:
                # 34-province year: copy non-Papua directly, split PAPUA & PAPUA BARAT by 2024 shares
                papua_children = {c for chs in PAPUA_GROUPS.values() for c in chs}
                for p in provs_38:
                    if p in papua_children:
                        continue
                    for m in metrics:
                        if st == "PR":
                            v = prov_panel.get((yr, "PR", p), {}).get(m, 0.0)
                        else:
                            v = (
                                prov_panel.get((yr, "PBN", p), {}).get(m, 0.0)
                                + prov_panel.get((yr, "PBS", p), {}).get(m, 0.0)
                            )
                        acc[(st, p)][m] += v
                for parent, children in PAPUA_GROUPS.items():
                    for m in metrics:
                        if st == "PR":
                            v_par = prov_panel.get((yr, "PR", parent), {}).get(m, 0.0)
                        else:
                            v_par = (
                                prov_panel.get((yr, "PBN", parent), {}).get(m, 0.0)
                                + prov_panel.get((yr, "PBS", parent), {}).get(m, 0.0)
                            )
                        for ch in children:
                            acc[(st, ch)][m] += v_par * papua_shares[(st, parent, m)][ch]

    n_yrs = float(len(years))
    for k in acc:
        for m in metrics:
            acc[k][m] /= n_yrs
    return acc


def ffloat(val: str | None) -> float:
    if val in (None, ""):
        return math.nan
    return float(val)


def fmt(val: float, digits: int = 4) -> str:
    if val is None or (isinstance(val, float) and math.isnan(val)):
        return ""
    return f"{val:.{digits}f}"


def main() -> None:
    ap = argparse.ArgumentParser(description="Build Indonesia 514-kabupaten oil palm COC CSV outputs and audit JSON.")
    ap.add_argument("--gcsc-yield-csv", type=Path, default=None, help="Optional path to WRI GCSC yield_factor_gadm2.csv comparator")
    args = ap.parse_args()

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    cfg = load_yaml(CFG_PATH)
    tracks, alloc_audit = compute_four_track_multipliers(cfg)
    gcsc_yields = load_gcsc_idn_yields(args.gcsc_yield_csv)

    oer = float(cfg["co_product_allocation"]["mill_kcp_exiting_per_ffb"]["oer_cpo"])
    co2_c = float(cfg["constants"]["co2_to_c"])
    ef_peat_ipcc = float(cfg["peat_oxidation_factors_tco2_ha_yr"]["ipcc_2013_wetlands_co2_plus_doc"])
    ef_peat_subs = float(cfg["peat_oxidation_factors_tco2_ha_yr"]["sea_subsidence_co2_only"])
    fame_lhv = float(cfg["co_product_allocation"]["lhv_mj_per_kg"]["fame"])
    bio_sched, soil_sched = load_searchinger_5c_schedules(DATA_DIR, cfg)

    tb = cfg["track_b_lsrg_frel"]
    frel_tbl = tb["moef_frel_2022_primary_tc_ha"]
    c_prod_b = float(tb["c_prod_full_pool_tc_ha"])
    soc_emp = float(tb["mineral_soc_loss_tc_ha"]["empirical_40pct_lac_0_30cm"])

    with open(KAB_DIT_2024_CSV) as f:
        dit_kabs = list(csv.DictReader(f))
    with open(KAB_PR_MY_CSV) as f:
        pr_my_by_code = {r["kabupaten_geocode"]: r for r in csv.DictReader(f)}
    with open(SPATIAL_CSV) as f:
        sp_by_code = {r["kabupaten_geocode"]: r for r in csv.DictReader(f)}

    # Load verified 2016-2025 provincial panel (CPO tables)
    prov_panel: dict[tuple[int, str, str], dict[str, float]] = {}
    with open(PROV_MY_CSV) as f:
        for r in csv.DictReader(f):
            if r["unit"] == "CPO":
                prov_panel[(int(r["year"]), r["status"], r["province_norm"])] = {
                    "tbm_ha": float(r["tbm_ha"]),
                    "tm_ha": float(r["tm_ha"]),
                    "ttm_ha": float(r["ttm_ha"]),
                    "total_ha": float(r["total_ha"]),
                    "cpo_t": float(r["production_t"]),
                }

    assert len(dit_kabs) == 514 and len(pr_my_by_code) == 514 and len(sp_by_code) == 514
    provs_38 = sorted({r["province_norm"] for r in dit_kabs})
    assert len(provs_38) == 38

    # Build exact 38-province window means:
    #   - PRIMARY: 5-year moving average (2020-2024)
    #   - COMPARATOR 1: 3-year moving average (2022-2024)
    #   - COMPARATOR 2: 2024 single-year ATAP
    prov_5yr = build_provincial_38_window_means(prov_panel, [2020, 2021, 2022, 2023, 2024], provs_38)
    prov_3yr = build_provincial_38_window_means(prov_panel, [2022, 2023, 2024], provs_38)
    prov_24 = build_provincial_38_window_means(prov_panel, [2024], provs_38)

    by_prov: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for r in dit_kabs:
        code = r["kabupaten_geocode"]
        by_prov[r["province_norm"]].append({
            "dit": r,
            "pr_my": pr_my_by_code[code],
            "sp": sp_by_code[code],
        })

    # Provincial-level spatial ED3/ED4 & peat fallback for producing kabupatens with 0 Descals pixels
    prov_spatial_means: dict[str, dict[str, float]] = {}
    for pnorm, items in by_prov.items():
        tot_d = sum(float(x["sp"]["descals2024_total_ha"]) for x in items)
        tot_peat = sum(float(x["sp"]["descals2024_peat_ha"]) for x in items)
        ed3_num = sum(float(x["sp"]["ed3_cnat_veg_tc_ha"]) * float(x["sp"]["ed3_covered_ha"]) for x in items if x["sp"]["ed3_cnat_veg_tc_ha"] != "")
        ed3_den = sum(float(x["sp"]["ed3_covered_ha"]) for x in items if x["sp"]["ed3_cnat_veg_tc_ha"] != "")
        ed4_num = sum(
            float(x["sp"]["ed4_cnat_soil1m_tc_ha"]) * max(0.0, float(x["sp"]["descals2024_total_ha"]) - float(x["sp"]["descals2024_peat_ha"]))
            for x in items
            if x["sp"]["ed4_cnat_soil1m_tc_ha"] != "" and (float(x["sp"]["descals2024_total_ha"]) - float(x["sp"]["descals2024_peat_ha"])) > 0
        )
        ed4_den = sum(
            max(0.0, float(x["sp"]["descals2024_total_ha"]) - float(x["sp"]["descals2024_peat_ha"]))
            for x in items
            if x["sp"]["ed4_cnat_soil1m_tc_ha"] != "" and (float(x["sp"]["descals2024_total_ha"]) - float(x["sp"]["descals2024_peat_ha"])) > 0
        )
        prov_spatial_means[pnorm] = {
            "peat_share": (tot_peat / tot_d) if tot_d > 0 else 0.0,
            "ed3": (ed3_num / ed3_den) if ed3_den > 0 else math.nan,
            "ed4": (ed4_num / ed4_den) if ed4_den > 0 else math.nan,
        }

    master_rows: list[dict[str, Any]] = []
    long_rows: list[dict[str, Any]] = []
    prov_ind_fallback_log: list[dict[str, Any]] = []

    for pnorm, items in sorted(by_prov.items()):
        # Provincial industrial allocation weights (Descals 2024 industrial -> total -> Ditjenbun PR fallback)
        sum_d_ind = sum(float(x["sp"]["descals2024_ind_ha"]) for x in items)
        sum_d_tot = sum(float(x["sp"]["descals2024_total_ha"]) for x in items)
        sum_pr_tot5 = sum(float(x["pr_my"]["pr_avg2020_2024_total_ha"]) for x in items)
        p_ind5 = prov_5yr[("IND", pnorm)]
        p_ind3 = prov_3yr[("IND", pnorm)]
        p_ind24 = prov_24[("IND", pnorm)]

        if sum_d_ind > 0:
            ind_method = "descals2024_industrial"
            weights = [float(x["sp"]["descals2024_ind_ha"]) / sum_d_ind for x in items]
        elif sum_d_tot > 0 and (p_ind5["total_ha"] > 0 or p_ind5["cpo_t"] > 0):
            ind_method = "descals2024_total_fallback"
            weights = [float(x["sp"]["descals2024_total_ha"]) / sum_d_tot for x in items]
            prov_ind_fallback_log.append({"province": pnorm, "method": ind_method, "ind_5yr_cpo_t": round(p_ind5["cpo_t"], 1)})
        elif sum_pr_tot5 > 0 and (p_ind5["total_ha"] > 0 or p_ind5["cpo_t"] > 0):
            ind_method = "ditjenbun_pr_area_fallback"
            weights = [float(x["pr_my"]["pr_avg2020_2024_total_ha"]) / sum_pr_tot5 for x in items]
            prov_ind_fallback_log.append({"province": pnorm, "method": ind_method, "ind_5yr_cpo_t": round(p_ind5["cpo_t"], 1)})
        else:
            ind_method = "none"
            weights = [0.0 for _ in items]

        # Reconcile each province's 3-census kabupaten PR profile (2020/2022/2024) to exact 5-yr (2020-2024)
        # and 2-census (2022/2024) to exact 3-yr (2022-2024) official provincial PR means (incorporating 2021 & 2023)
        p_pr5 = prov_5yr[("PR", pnorm)]
        p_pr3 = prov_3yr[("PR", pnorm)]
        metrics_pr = [("tbm_ha", "tbm_ha"), ("tm_ha", "tm_ha"), ("tr_ha", "ttm_ha"), ("total_ha", "total_ha"), ("cpo_t", "cpo_t")]
        scale5: dict[str, float] = {}
        scale3: dict[str, float] = {}
        for k_kab, k_prov in metrics_pr:
            s5 = sum(float(x["pr_my"][f"pr_avg2020_2024_{k_kab}"]) for x in items)
            s3 = sum(float(x["pr_my"][f"pr_avg2022_2024_{k_kab}"]) for x in items)
            scale5[k_kab] = (p_pr5[k_prov] / s5) if s5 > 0 else 1.0
            scale3[k_kab] = (p_pr3[k_prov] / s3) if s3 > 0 else 1.0

        for x, w_ind in zip(items, weights):
            dit = x["dit"]
            pr_my = x["pr_my"]
            sp = x["sp"]

            # PRIMARY 5-year moving average (2020-2024)
            pr_tbm = float(pr_my["pr_avg2020_2024_tbm_ha"]) * scale5["tbm_ha"]
            pr_tm = float(pr_my["pr_avg2020_2024_tm_ha"]) * scale5["tm_ha"]
            pr_tr = float(pr_my["pr_avg2020_2024_tr_ha"]) * scale5["tr_ha"]
            pr_tot = pr_tbm + pr_tm + pr_tr
            pr_cpo = float(pr_my["pr_avg2020_2024_cpo_t"]) * scale5["cpo_t"]

            ind_tbm = p_ind5["tbm_ha"] * w_ind
            ind_tm = p_ind5["tm_ha"] * w_ind
            ind_tr = p_ind5["ttm_ha"] * w_ind
            ind_tot = ind_tbm + ind_tm + ind_tr
            ind_cpo = p_ind5["cpo_t"] * w_ind

            tot_tbm = pr_tbm + ind_tbm
            tot_tm = pr_tm + ind_tm
            tot_tr = pr_tr + ind_tr
            tot_tm_tbm = tot_tm + tot_tbm
            tot_planted = pr_tot + ind_tot
            tot_cpo = pr_cpo + ind_cpo
            tot_ffb = tot_cpo / oer

            # COMPARATOR 1: 3-year moving average (2022-2024)
            tot3_tm_tbm = (
                float(pr_my["pr_avg2022_2024_tm_ha"]) * scale3["tm_ha"]
                + float(pr_my["pr_avg2022_2024_tbm_ha"]) * scale3["tbm_ha"]
                + (p_ind3["tm_ha"] + p_ind3["tbm_ha"]) * w_ind
            )
            tot3_cpo = float(pr_my["pr_avg2022_2024_cpo_t"]) * scale3["cpo_t"] + p_ind3["cpo_t"] * w_ind
            tot3_ffb = tot3_cpo / oer

            # COMPARATOR 2: 2024 single-year ATAP
            tot24_tm_tbm = (
                float(pr_my["pr_2024_tm_ha"]) + float(pr_my["pr_2024_tbm_ha"])
                + (p_ind24["tm_ha"] + p_ind24["tbm_ha"]) * w_ind
            )
            tot24_cpo = float(pr_my["pr_2024_cpo_t"]) + p_ind24["cpo_t"] * w_ind
            tot24_ffb = tot24_cpo / oer

            d_ind = float(sp["descals2024_ind_ha"])
            d_smh = float(sp["descals2024_smh_ha"])
            d_tot = float(sp["descals2024_total_ha"])
            d_peat = float(sp["descals2024_peat_ha"])

            is_producing = tot_cpo > 0 and tot_tm_tbm > 0

            # Multi-year & comparator yield denominators (t FFB / ha / yr)
            y_ffb_tm_tbm = (tot_ffb / tot_tm_tbm) if (is_producing and tot_tm_tbm > 0) else math.nan
            y_ffb_tm_only = (tot_ffb / tot_tm) if (tot_cpo > 0 and tot_tm > 0) else math.nan
            y_ffb_all_planted = (tot_ffb / tot_planted) if (tot_cpo > 0 and tot_planted > 0) else math.nan
            y_cpo_tm_tbm = (tot_cpo / tot_tm_tbm) if (is_producing and tot_tm_tbm > 0) else math.nan
            y_ffb_3yr_tm_tbm = (tot3_ffb / tot3_tm_tbm) if (tot3_cpo > 0 and tot3_tm_tbm > 0) else math.nan
            y_ffb_2024_tm_tbm = (tot24_ffb / tot24_tm_tbm) if (tot24_cpo > 0 and tot24_tm_tbm > 0) else math.nan
            y_gcsc = gcsc_yields.get(dit["gid_2_gadm41"], math.nan)

            # Spatial carbon inputs: blank peat_share for non-producing districts; for producing districts
            # use Descals 2024 palm pixels, falling back to polygon centroid/provincial mean if Descals == 0.
            if not is_producing:
                peat_share = math.nan
                ed3 = ffloat(sp["centroid_ed3_tc_ha"])
                ed4 = ffloat(sp["centroid_ed4_tc_ha"])
                spatial_basis = "non_producing"
            elif d_tot > 0:
                peat_share = ffloat(sp["peat_share"])
                ed3 = ffloat(sp["ed3_cnat_veg_tc_ha"])
                ed4 = ffloat(sp["ed4_cnat_soil1m_tc_ha"])
                spatial_basis = "descals2024_palm_pixels"
                if math.isnan(ed3):
                    ed3 = ffloat(sp["centroid_ed3_tc_ha"])
                    if math.isnan(ed3):
                        ed3 = prov_spatial_means[pnorm]["ed3"]
                    spatial_basis = "descals2024_palm_pixels_ed3_fallback"
                if math.isnan(ed4):
                    ed4 = ffloat(sp["centroid_ed4_tc_ha"])
                    if math.isnan(ed4):
                        ed4 = prov_spatial_means[pnorm]["ed4"]
                    spatial_basis = "descals2024_palm_pixels_ed4_fallback"
            else:
                peat_share = 0.0
                ed3 = ffloat(sp["centroid_ed3_tc_ha"])
                ed4 = ffloat(sp["centroid_ed4_tc_ha"])
                if math.isnan(ed3):
                    ed3 = prov_spatial_means[pnorm]["ed3"]
                if math.isnan(ed4):
                    ed4 = prov_spatial_means[pnorm]["ed4"]
                spatial_basis = "centroid_fallback_zero_descals"

            # Compute per-ha and per-product COC for every producing kabupaten
            if is_producing and not math.isnan(ed3) and not math.isnan(ed4):
                # Pool 2: Drained organic soil (peat) — recurring annual oxidation, NEVER divided by 25 yr
                peat_ha_ipcc = peat_share * ef_peat_ipcc
                peat_ha_subs = peat_share * ef_peat_subs

                # PRIMARY METHOD — Track B (LSRG Ch. 8 Eq. 8.3-8.4, AnP = 25 yr)
                isl = dit["island_frel"]
                c_frel_dry = float(frel_tbl[isl]["primary_dryland"])
                c_frel_swp = float(frel_tbl[isl]["primary_swamp"])
                c_frel_wtd = (1.0 - peat_share) * c_frel_dry + peat_share * c_frel_swp

                # Pool 1: Biomass + DOM + mineral SOC (mineral SOC strictly on mineral-soil fraction 1 - peat_share)
                dc_b_ipcc_soc = max(0.0, c_frel_wtd - c_prod_b)
                dc_b_emp_soc = dc_b_ipcc_soc + (1.0 - peat_share) * soc_emp

                tb25_pool1_emp_soc = dc_b_emp_soc * co2_c / 25.0
                tb25_pool1_ipcc_soc = dc_b_ipcc_soc * co2_c / 25.0
                tb20_pool1_emp_soc = dc_b_emp_soc * co2_c / 20.0
                tb30_pool1_emp_soc = dc_b_emp_soc * co2_c / 30.0

                # Track B Total COC (Pool 1 + Pool 2)
                tb25_primary_ipcc_peat = tb25_pool1_emp_soc + peat_ha_ipcc      # PRIMARY HEADLINE: 25 yr, empirical mineral SOC proxy + IPCC 2013 peat
                tb25_emp_soc_subs_peat = tb25_pool1_emp_soc + peat_ha_subs      # High-peat comparator: 25 yr, empirical mineral SOC proxy + SEA subsidence on-site CO2 peat
                tb25_ipcc_soc_ipcc_peat = tb25_pool1_ipcc_soc + peat_ha_ipcc    # Zero mineral SOC sensitivity + IPCC 2013 peat
                tb20_emp_soc_ipcc_peat = tb20_pool1_emp_soc + peat_ha_ipcc      # LSRG 20-yr LCL sensitivity
                tb30_emp_soc_ipcc_peat = tb30_pool1_emp_soc + peat_ha_ipcc      # WRI 30-yr sensitivity

                # BENCHMARK METHOD — Track A (Searchinger et al. 2018 MOESM2 Sheets 5 & 5c, 4%/2%/6% discounting)
                ta4_pool1 = searchinger_biomass_min_soc_tco2_ha_yr(ed3, ed4, peat_share, cfg, 0.04, bio_sched, soil_sched)
                ta2_pool1 = searchinger_biomass_min_soc_tco2_ha_yr(ed3, ed4, peat_share, cfg, 0.02, bio_sched, soil_sched)
                ta6_pool1 = searchinger_biomass_min_soc_tco2_ha_yr(ed3, ed4, peat_share, cfg, 0.06, bio_sched, soil_sched)

                ta4_ipcc_peat = ta4_pool1 + peat_ha_ipcc
                ta4_subs_peat = ta4_pool1 + peat_ha_subs
                ta2_ipcc_peat = ta2_pool1 + peat_ha_ipcc
                ta6_ipcc_peat = ta6_pool1 + peat_ha_ipcc

                # Per-t FFB (primary 5-yr 2020-2024 TM+TBM yield basis)
                ffb_tb25_primary = tb25_primary_ipcc_peat / y_ffb_tm_tbm
                ffb_tb25_pool1 = tb25_pool1_emp_soc / y_ffb_tm_tbm
                ffb_peat_ipcc = peat_ha_ipcc / y_ffb_tm_tbm
                ffb_tb25_subs_peat = tb25_emp_soc_subs_peat / y_ffb_tm_tbm
                ffb_tb25_ipcc_soc = tb25_ipcc_soc_ipcc_peat / y_ffb_tm_tbm
                ffb_tb20_ipcc_peat = tb20_emp_soc_ipcc_peat / y_ffb_tm_tbm
                ffb_tb30_ipcc_peat = tb30_emp_soc_ipcc_peat / y_ffb_tm_tbm

                ffb_ta4_ipcc = ta4_ipcc_peat / y_ffb_tm_tbm
                ffb_ta4_subs = ta4_subs_peat / y_ffb_tm_tbm
                ffb_ta2_ipcc = ta2_ipcc_peat / y_ffb_tm_tbm
                ffb_ta6_ipcc = ta6_ipcc_peat / y_ffb_tm_tbm

                # Yield-basis & time-window comparators on primary Track B 25-yr (empirical mineral SOC proxy + IPCC peat)
                ffb_tb25_tm_only = (tb25_primary_ipcc_peat / y_ffb_tm_only) if not math.isnan(y_ffb_tm_only) else math.nan
                ffb_tb25_all_planted = (tb25_primary_ipcc_peat / y_ffb_all_planted) if not math.isnan(y_ffb_all_planted) else math.nan
                ffb_tb25_3yr = (tb25_primary_ipcc_peat / y_ffb_3yr_tm_tbm) if not math.isnan(y_ffb_3yr_tm_tbm) else math.nan
                ffb_tb25_2024 = (tb25_primary_ipcc_peat / y_ffb_2024_tm_tbm) if not math.isnan(y_ffb_2024_tm_tbm) else math.nan

                # Headline primary economic-track CPO & FAME
                cpo_econ_tb25_primary = ffb_tb25_primary * tracks["economic"]["CPO"]
                cpo_econ_tb25_subs_peat = ffb_tb25_subs_peat * tracks["economic"]["CPO"]
                cpo_econ_ta4_ipcc = ffb_ta4_ipcc * tracks["economic"]["CPO"]
                fame_econ_tb25_primary_t = ffb_tb25_primary * tracks["economic"]["FAME"]
                fame_econ_tb25_primary_mj = fame_econ_tb25_primary_t * 1000.0 / fame_lhv
                fame_hyb_tb25_primary_mj = (ffb_tb25_primary * tracks["hybrid"]["FAME"]) * 1000.0 / fame_lhv

                # Emit long-format rows: 4 allocation tracks x 11 products
                for tname in ["economic", "hybrid", "full_chain_energy", "full_chain_mass"]:
                    for prod in PRODUCTS:
                        mu = tracks[tname][prod]
                        v_tb25_pri = ffb_tb25_primary * mu
                        v_tb25_p1 = ffb_tb25_pool1 * mu
                        v_tb25_p2 = ffb_peat_ipcc * mu
                        v_tb25_sp = ffb_tb25_subs_peat * mu
                        v_tb25_ipccs = ffb_tb25_ipcc_soc * mu
                        v_tb20 = ffb_tb20_ipcc_peat * mu
                        v_tb30 = ffb_tb30_ipcc_peat * mu
                        v_tb25_tm = (ffb_tb25_tm_only * mu) if not math.isnan(ffb_tb25_tm_only) else math.nan
                        v_tb25_2024 = (ffb_tb25_2024 * mu) if not math.isnan(ffb_tb25_2024) else math.nan
                        v_ta4_ipcc = ffb_ta4_ipcc * mu
                        v_ta4_sp = ffb_ta4_subs * mu
                        v_ta2_ipcc = ffb_ta2_ipcc * mu
                        v_ta6_ipcc = ffb_ta6_ipcc * mu
                        long_rows.append({
                            "province_geocode": dit["province_geocode"],
                            "kabupaten_geocode": dit["kabupaten_geocode"],
                            "province_name": dit["province_name"],
                            "kabupaten_name": dit["kabupaten_name"],
                            "island_frel": isl,
                            "gid_1_gadm41": dit["gid_1_gadm41"],
                            "gid_2_gadm41": dit["gid_2_gadm41"],
                            "gadm_match_status": dit["gadm_match_status"],
                            "allocation_track": tname,
                            "product": prod,
                            "ffb_eq_multiplier": f"{mu:.6f}",
                            "yield_window_primary": "2020-2024_5yr_MA",
                            "yield_basis_primary": "TM+TBM",
                            # Primary Track B (LSRG 25 yr) — decomposed into exact IPCC pools
                            "coc_trackB_25yr_biomass_dom_min_soc_tco2e_t": f"{v_tb25_p1:.4f}",
                            "coc_trackB_25yr_drained_organic_soil_ipcc_tco2e_t": f"{v_tb25_p2:.4f}",
                            "coc_trackB_25yr_primary_total_tco2e_t": f"{v_tb25_pri:.4f}",
                            "coc_trackB_25yr_sea_subsidence_peat_total_tco2e_t": f"{v_tb25_sp:.4f}",
                            "coc_trackB_25yr_ipcc_soc_ipcc_peat_tco2e_t": f"{v_tb25_ipccs:.4f}",
                            "coc_trackB_20yr_ipcc_peat_tco2e_t": f"{v_tb20:.4f}",
                            "coc_trackB_30yr_ipcc_peat_tco2e_t": f"{v_tb30:.4f}",
                            "coc_trackB_25yr_primary_tm_only_tco2e_t": fmt(v_tb25_tm, 4),
                            "coc_trackB_25yr_primary_2024_1yr_tco2e_t": fmt(v_tb25_2024, 4),
                            # Benchmark Track A (Searchinger 2018 MOESM2 exact schedule)
                            "coc_trackA_4pct_ipcc_peat_tco2e_t": f"{v_ta4_ipcc:.4f}",
                            "coc_trackA_4pct_sea_subsidence_peat_tco2e_t": f"{v_ta4_sp:.4f}",
                            "coc_trackA_2pct_ipcc_peat_tco2e_t": f"{v_ta2_ipcc:.4f}",
                            "coc_trackA_6pct_ipcc_peat_tco2e_t": f"{v_ta6_ipcc:.4f}",
                            # FAME energy intensity (g CO2e / MJ)
                            "fame_trackB_25yr_primary_gco2e_mj": f"{v_tb25_pri * 1000.0 / fame_lhv:.2f}" if prod == "FAME" else "",
                            "fame_trackA_4pct_ipcc_peat_gco2e_mj": f"{v_ta4_ipcc * 1000.0 / fame_lhv:.2f}" if prod == "FAME" else "",
                        })
            else:
                peat_ha_ipcc = peat_ha_subs = c_frel_wtd = math.nan
                tb25_pool1_emp_soc = tb25_pool1_ipcc_soc = tb25_primary_ipcc_peat = tb25_emp_soc_subs_peat = tb25_ipcc_soc_ipcc_peat = math.nan
                ta4_pool1 = ta2_pool1 = ta6_pool1 = ta4_ipcc_peat = ta4_subs_peat = ta2_ipcc_peat = ta6_ipcc_peat = math.nan
                ffb_tb25_primary = ffb_tb25_pool1 = ffb_peat_ipcc = ffb_tb25_subs_peat = ffb_tb25_ipcc_soc = math.nan
                ffb_tb25_tm_only = ffb_tb25_all_planted = ffb_tb25_3yr = ffb_tb25_2024 = ffb_ta4_ipcc = ffb_ta4_subs = math.nan
                cpo_econ_tb25_primary = cpo_econ_tb25_subs_peat = cpo_econ_ta4_ipcc = math.nan
                fame_econ_tb25_primary_t = fame_econ_tb25_primary_mj = fame_hyb_tb25_primary_mj = math.nan

            master_rows.append({
                "province_geocode": dit["province_geocode"],
                "kabupaten_geocode": dit["kabupaten_geocode"],
                "province_name": dit["province_name"],
                "kabupaten_name": dit["kabupaten_name"],
                "island_frel": dit["island_frel"],
                "gid_0": dit["gid_0"],
                "gid_1_gadm41": dit["gid_1_gadm41"],
                "gid_2_gadm41": dit["gid_2_gadm41"],
                "gadm_match_status": dit["gadm_match_status"],
                "is_palm_producing": 1 if is_producing else 0,
                "ind_allocation_method": ind_method,
                "spatial_basis": spatial_basis,
                # 5-year moving-average (2020-2024) areas & production (6-decimal precision prevents CSV-vs-XLSX drift)
                "pr_tbm_ha": round(pr_tbm, 6),
                "pr_tm_ha": round(pr_tm, 6),
                "pr_tr_ha": round(pr_tr, 6),
                "pr_total_ha": round(pr_tot, 6),
                "pr_cpo_t": round(pr_cpo, 6),
                "ind_tbm_ha": round(ind_tbm, 6),
                "ind_tm_ha": round(ind_tm, 6),
                "ind_tr_ha": round(ind_tr, 6),
                "ind_total_ha": round(ind_tot, 6),
                "ind_cpo_t": round(ind_cpo, 6),
                "total_tbm_ha": round(tot_tbm, 6),
                "total_tm_ha": round(tot_tm, 6),
                "total_tr_ha": round(tot_tr, 6),
                "total_tm_tbm_ha": round(tot_tm_tbm, 6),
                "total_planted_ha": round(tot_planted, 6),
                "total_cpo_t": round(tot_cpo, 6),
                "total_ffb_t": round(tot_ffb, 6),
                # Spatial footprint & drained organic soil share
                "descals2024_ind_ha": round(d_ind, 6),
                "descals2024_smh_ha": round(d_smh, 6),
                "descals2024_total_ha": round(d_tot, 6),
                "descals2024_peat_ha": round(d_peat, 6),
                "peat_share": fmt(peat_share, 6),
                # Yields (t FFB / ha / yr): 5-yr primary + TM-only + all-planted + 3-yr + 2024 1-yr + GCSC
                "yield_ffb_5yr_tm_tbm_t_ha": fmt(y_ffb_tm_tbm, 4),
                "yield_ffb_5yr_tm_only_t_ha": fmt(y_ffb_tm_only, 4),
                "yield_ffb_5yr_all_planted_t_ha": fmt(y_ffb_all_planted, 4),
                "yield_cpo_5yr_tm_tbm_t_ha": fmt(y_cpo_tm_tbm, 4),
                "yield_ffb_3yr_2022_2024_tm_tbm_t_ha": fmt(y_ffb_3yr_tm_tbm, 4),
                "yield_ffb_2024_1yr_tm_tbm_t_ha": fmt(y_ffb_2024_tm_tbm, 4),
                "gcsc_mapspam_oilp_yield_t_ha": fmt(y_gcsc, 4),
                # Carbon stocks (t C / ha)
                "frel_cnat_primary_tc_ha": fmt(c_frel_wtd, 3),
                "ed3_cnat_biomass_dom_tc_ha": fmt(ed3, 3),
                "ed4_cnat_mineral_soil1m_tc_ha": fmt(ed4, 3),
                # Per-hectare COC (t CO2e / ha / yr) — exact IPCC pool decomposition
                "coc_ha_trackB_25yr_biomass_dom_min_soc_tco2_ha_yr": fmt(tb25_pool1_emp_soc, 4),
                "coc_ha_trackB_25yr_biomass_dom_ipcc_soc0_tco2_ha_yr": fmt(tb25_pool1_ipcc_soc, 4),
                "coc_ha_drained_organic_soil_ipcc_tco2_ha_yr": fmt(peat_ha_ipcc, 4),
                "coc_ha_drained_organic_soil_sea_subsidence_tco2_ha_yr": fmt(peat_ha_subs, 4),
                "coc_ha_trackB_25yr_primary_total_tco2_ha_yr": fmt(tb25_primary_ipcc_peat, 4),
                "coc_ha_trackB_25yr_sea_subsidence_peat_total_tco2_ha_yr": fmt(tb25_emp_soc_subs_peat, 4),
                "coc_ha_trackB_25yr_ipcc_soc0_ipcc_peat_tco2_ha_yr": fmt(tb25_ipcc_soc_ipcc_peat, 4),
                "coc_ha_trackA_4pct_biomass_dom_min_soc_tco2_ha_yr": fmt(ta4_pool1, 4),
                "coc_ha_trackA_4pct_ipcc_peat_total_tco2_ha_yr": fmt(ta4_ipcc_peat, 4),
                "coc_ha_trackA_4pct_sea_subsidence_peat_total_tco2_ha_yr": fmt(ta4_subs_peat, 4),
                # Per-tonne FFB COC (t CO2e / t FFB)
                "coc_ffb_trackB_25yr_biomass_dom_min_soc_tco2e_t": fmt(ffb_tb25_pool1, 4),
                "coc_ffb_drained_organic_soil_ipcc_tco2e_t": fmt(ffb_peat_ipcc, 4),
                "coc_ffb_trackB_25yr_primary_total_tco2e_t": fmt(ffb_tb25_primary, 4),
                "coc_ffb_trackB_25yr_sea_subsidence_peat_total_tco2e_t": fmt(ffb_tb25_subs_peat, 4),
                "coc_ffb_trackB_25yr_ipcc_soc0_ipcc_peat_tco2e_t": fmt(ffb_tb25_ipcc_soc, 4),
                "coc_ffb_trackB_25yr_primary_tm_only_tco2e_t": fmt(ffb_tb25_tm_only, 4),
                "coc_ffb_trackB_25yr_primary_all_planted_tco2e_t": fmt(ffb_tb25_all_planted, 4),
                "coc_ffb_trackB_25yr_primary_3yr_ma_tco2e_t": fmt(ffb_tb25_3yr, 4),
                "coc_ffb_trackB_25yr_primary_2024_1yr_tco2e_t": fmt(ffb_tb25_2024, 4),
                "coc_ffb_trackA_4pct_ipcc_peat_total_tco2e_t": fmt(ffb_ta4_ipcc, 4),
                "coc_ffb_trackA_4pct_sea_subsidence_peat_total_tco2e_t": fmt(ffb_ta4_subs, 4),
                # Headline Economic-track CPO & FAME (Track B 25-yr primary + Track A benchmark)
                "coc_cpo_econ_trackB_25yr_primary_tco2e_t": fmt(cpo_econ_tb25_primary, 4),
                "coc_cpo_econ_trackB_25yr_sea_subsidence_peat_tco2e_t": fmt(cpo_econ_tb25_subs_peat, 4),
                "coc_cpo_econ_trackA_4pct_ipcc_peat_tco2e_t": fmt(cpo_econ_ta4_ipcc, 4),
                "coc_fame_econ_trackB_25yr_primary_tco2e_t": fmt(fame_econ_tb25_primary_t, 4),
                "coc_fame_econ_trackB_25yr_primary_gco2e_mj": fmt(fame_econ_tb25_primary_mj, 2),
                "coc_fame_hybrid_trackB_25yr_primary_gco2e_mj": fmt(fame_hyb_tb25_primary_mj, 2),
            })

    # Write Master 514 CSV
    master_path = OUT_DIR / "indonesia_kabupaten_514_coc_master.csv"
    with open(master_path, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(master_rows[0].keys()), lineterminator="\n")
        w.writeheader()
        w.writerows(master_rows)

    # Write Long Products CSV
    long_path = OUT_DIR / "indonesia_kabupaten_514_coc_products_long.csv"
    with open(long_path, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(long_rows[0].keys()), lineterminator="\n")
        w.writeheader()
        w.writerows(long_rows)

    # 38-province + INDONESIA national production-weighted / area-weighted summary
    def aggregate_group(rows: list[dict[str, Any]], pcode: str, pname: str, isl: str) -> dict[str, Any]:
        prod_rows = [r for r in rows if r["is_palm_producing"] == 1 and r["coc_ha_trackB_25yr_primary_total_tco2_ha_yr"] != ""]
        n_kab = len(rows)
        n_prod = len(prod_rows)
        tm = sum(r["total_tm_ha"] for r in rows)
        tbm = sum(r["total_tbm_ha"] for r in rows)
        tr = sum(r["total_tr_ha"] for r in rows)
        tm_tbm = sum(r["total_tm_tbm_ha"] for r in rows)
        planted = sum(r["total_planted_ha"] for r in rows)
        # Producing-district denominators ensure numerator (LU_COC) and denominator cover the exact same districts
        tm_prod = sum(r["total_tm_ha"] for r in prod_rows)
        tm_tbm_prod = sum(r["total_tm_tbm_ha"] for r in prod_rows)
        cpo = sum(r["total_cpo_t"] for r in rows)
        ffb = sum(r["total_ffb_t"] for r in rows)
        d_tot = sum(r["descals2024_total_ha"] for r in rows)
        d_peat = sum(r["descals2024_peat_ha"] for r in rows)

        if ffb > 0 and tm_tbm_prod > 0 and prod_rows:
            lu_tb25_p1 = sum(r["total_tm_tbm_ha"] * float(r["coc_ha_trackB_25yr_biomass_dom_min_soc_tco2_ha_yr"]) for r in prod_rows)
            lu_peat_ipcc = sum(r["total_tm_tbm_ha"] * float(r["coc_ha_drained_organic_soil_ipcc_tco2_ha_yr"]) for r in prod_rows)
            lu_peat_subs = sum(r["total_tm_tbm_ha"] * float(r["coc_ha_drained_organic_soil_sea_subsidence_tco2_ha_yr"]) for r in prod_rows)
            lu_tb25_pri = lu_tb25_p1 + lu_peat_ipcc
            lu_tb25_sp = lu_tb25_p1 + lu_peat_subs
            lu_tb25_ipccs = sum(r["total_tm_tbm_ha"] * float(r["coc_ha_trackB_25yr_ipcc_soc0_ipcc_peat_tco2_ha_yr"]) for r in prod_rows)
            lu_ta4_p1 = sum(r["total_tm_tbm_ha"] * float(r["coc_ha_trackA_4pct_biomass_dom_min_soc_tco2_ha_yr"]) for r in prod_rows)
            lu_ta4_ipcc = lu_ta4_p1 + lu_peat_ipcc
            lu_ta4_sp = lu_ta4_p1 + lu_peat_subs
            lu_tb25_pri_tm = sum(r["total_tm_ha"] * float(r["coc_ha_trackB_25yr_primary_total_tco2_ha_yr"]) for r in prod_rows)

            ha_tb25_p1 = lu_tb25_p1 / tm_tbm_prod
            ha_peat_ipcc = lu_peat_ipcc / tm_tbm_prod
            ha_tb25_pri = lu_tb25_pri / tm_tbm_prod
            ha_tb25_sp = lu_tb25_sp / tm_tbm_prod
            ha_tb25_ipccs = lu_tb25_ipccs / tm_tbm_prod
            ha_ta4_ipcc = lu_ta4_ipcc / tm_tbm_prod
            ha_ta4_sp = lu_ta4_sp / tm_tbm_prod

            ffb_tb25_p1 = lu_tb25_p1 / ffb
            ffb_peat_ipcc = lu_peat_ipcc / ffb
            ffb_tb25_pri = lu_tb25_pri / ffb
            ffb_tb25_sp = lu_tb25_sp / ffb
            ffb_tb25_ipccs = lu_tb25_ipccs / ffb
            ffb_tb25_tm = lu_tb25_pri_tm / ffb
            ffb_ta4_ipcc = lu_ta4_ipcc / ffb
            ffb_ta4_subs = lu_ta4_sp / ffb

            peat_area_wtd = sum(r["total_tm_tbm_ha"] * float(r["peat_share"]) for r in prod_rows) / tm_tbm_prod
            y_tm_tbm = ffb / tm_tbm_prod
            y_tm = ffb / tm_prod if tm_prod > 0 else math.nan
        else:
            lu_tb25_p1 = lu_peat_ipcc = lu_tb25_pri = lu_tb25_sp = lu_ta4_ipcc = math.nan
            ha_tb25_p1 = ha_peat_ipcc = ha_tb25_pri = ha_tb25_sp = ha_tb25_ipccs = ha_ta4_ipcc = ha_ta4_sp = math.nan
            ffb_tb25_p1 = ffb_peat_ipcc = ffb_tb25_pri = ffb_tb25_sp = ffb_tb25_ipccs = ffb_tb25_tm = ffb_ta4_ipcc = ffb_ta4_subs = math.nan
            peat_area_wtd = y_tm_tbm = y_tm = math.nan

        return {
            "province_geocode": pcode,
            "province_name": pname,
            "island_frel": isl,
            "n_kabupatens": n_kab,
            "n_producing_kabupatens": n_prod,
            "total_tm_ha": round(tm, 1),
            "total_tbm_ha": round(tbm, 1),
            "total_tr_ha": round(tr, 1),
            "total_tm_tbm_ha": round(tm_tbm, 1),
            "producing_tm_tbm_ha": round(tm_tbm_prod, 1),
            "total_planted_ha": round(planted, 1),
            "total_cpo_t": round(cpo, 1),
            "total_ffb_t": round(ffb, 1),
            "descals2024_total_ha": round(d_tot, 1),
            "descals2024_peat_ha": round(d_peat, 1),
            "peat_share_tm_tbm_wtd": fmt(peat_area_wtd, 4),
            "yield_ffb_5yr_tm_tbm_t_ha": fmt(y_tm_tbm, 3),
            "yield_ffb_5yr_tm_only_t_ha": fmt(y_tm, 3),
            "lu_coc_trackB_25yr_biomass_dom_min_soc_mtco2_yr": fmt(lu_tb25_p1 / 1e6, 3) if not math.isnan(lu_tb25_p1) else "",
            "lu_coc_drained_organic_soil_ipcc_mtco2_yr": fmt(lu_peat_ipcc / 1e6, 3) if not math.isnan(lu_peat_ipcc) else "",
            "lu_coc_trackB_25yr_primary_total_mtco2_yr": fmt(lu_tb25_pri / 1e6, 3) if not math.isnan(lu_tb25_pri) else "",
            "lu_coc_trackB_25yr_sea_subsidence_peat_total_mtco2_yr": fmt(lu_tb25_sp / 1e6, 3) if not math.isnan(lu_tb25_sp) else "",
            "lu_coc_trackA_4pct_ipcc_peat_total_mtco2_yr": fmt(lu_ta4_ipcc / 1e6, 3) if not math.isnan(lu_ta4_ipcc) else "",
            "coc_ha_trackB_25yr_biomass_dom_min_soc_tco2_ha_yr": fmt(ha_tb25_p1, 3),
            "coc_ha_drained_organic_soil_ipcc_tco2_ha_yr": fmt(ha_peat_ipcc, 3),
            "coc_ha_trackB_25yr_primary_total_tco2_ha_yr": fmt(ha_tb25_pri, 3),
            "coc_ha_trackB_25yr_sea_subsidence_peat_total_tco2_ha_yr": fmt(ha_tb25_sp, 3),
            "coc_ha_trackB_25yr_ipcc_soc0_ipcc_peat_tco2_ha_yr": fmt(ha_tb25_ipccs, 3),
            "coc_ha_trackA_4pct_ipcc_peat_total_tco2_ha_yr": fmt(ha_ta4_ipcc, 3),
            "coc_ha_trackA_4pct_sea_subsidence_peat_total_tco2_ha_yr": fmt(ha_ta4_sp, 3),
            "coc_ffb_trackB_25yr_biomass_dom_min_soc_tco2e_t": fmt(ffb_tb25_p1, 4),
            "coc_ffb_drained_organic_soil_ipcc_tco2e_t": fmt(ffb_peat_ipcc, 4),
            "coc_ffb_trackB_25yr_primary_total_tco2e_t": fmt(ffb_tb25_pri, 4),
            "coc_ffb_trackB_25yr_sea_subsidence_peat_total_tco2e_t": fmt(ffb_tb25_sp, 4),
            "coc_ffb_trackB_25yr_ipcc_soc0_ipcc_peat_tco2e_t": fmt(ffb_tb25_ipccs, 4),
            "coc_ffb_trackB_25yr_primary_tm_only_tco2e_t": fmt(ffb_tb25_tm, 4),
            "coc_ffb_trackA_4pct_ipcc_peat_total_tco2e_t": fmt(ffb_ta4_ipcc, 4),
            "coc_ffb_trackA_4pct_sea_subsidence_peat_total_tco2e_t": fmt(ffb_ta4_subs, 4),
            # 4-track CPO & FAME headlines (Primary Track B 25-yr + Track A benchmark)
            "coc_cpo_econ_tb25_primary_tco2e_t": fmt(ffb_tb25_pri * tracks["economic"]["CPO"], 3) if not math.isnan(ffb_tb25_pri) else "",
            "coc_cpo_econ_tb25_sea_subsidence_peat_tco2e_t": fmt(ffb_tb25_sp * tracks["economic"]["CPO"], 3) if not math.isnan(ffb_tb25_sp) else "",
            "coc_cpo_econ_tb25_primary_tm_only_tco2e_t": fmt(ffb_tb25_tm * tracks["economic"]["CPO"], 3) if not math.isnan(ffb_tb25_tm) else "",
            "coc_cpo_econ_ta4_ipcc_tco2e_t": fmt(ffb_ta4_ipcc * tracks["economic"]["CPO"], 3) if not math.isnan(ffb_ta4_ipcc) else "",
            "coc_cpo_energy_tb25_primary_tco2e_t": fmt(ffb_tb25_pri * tracks["full_chain_energy"]["CPO"], 3) if not math.isnan(ffb_tb25_pri) else "",
            "coc_cpo_mass_tb25_primary_tco2e_t": fmt(ffb_tb25_pri * tracks["full_chain_mass"]["CPO"], 3) if not math.isnan(ffb_tb25_pri) else "",
            "coc_fame_econ_tb25_primary_gco2e_mj": fmt(ffb_tb25_pri * tracks["economic"]["FAME"] * 1000.0 / fame_lhv, 1) if not math.isnan(ffb_tb25_pri) else "",
            "coc_fame_hybrid_tb25_primary_gco2e_mj": fmt(ffb_tb25_pri * tracks["hybrid"]["FAME"] * 1000.0 / fame_lhv, 1) if not math.isnan(ffb_tb25_pri) else "",
            "coc_fame_energy_tb25_primary_gco2e_mj": fmt(ffb_tb25_pri * tracks["full_chain_energy"]["FAME"] * 1000.0 / fame_lhv, 1) if not math.isnan(ffb_tb25_pri) else "",
            "coc_fame_mass_tb25_primary_gco2e_mj": fmt(ffb_tb25_pri * tracks["full_chain_mass"]["FAME"] * 1000.0 / fame_lhv, 1) if not math.isnan(ffb_tb25_pri) else "",
        }

    by_pcode: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for r in master_rows:
        by_pcode[r["province_geocode"]].append(r)

    summary_rows = []
    for pcode in sorted(by_pcode.keys()):
        g = by_pcode[pcode]
        summary_rows.append(aggregate_group(g, pcode, g[0]["province_name"], g[0]["island_frel"]))
    nat_row = aggregate_group(master_rows, "00", "INDONESIA (TOTAL)", "National")
    summary_rows.append(nat_row)

    summary_path = OUT_DIR / "indonesia_province_38_national_coc_summary.csv"
    with open(summary_path, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(summary_rows[0].keys()), lineterminator="\n")
        w.writeheader()
        w.writerows(summary_rows)

    # Statistical reconciliation audit against exact 2020-2024 5-year national mean
    n_prod_kabs = sum(1 for r in master_rows if r["is_palm_producing"] == 1)
    n_descals_kabs = sum(1 for r in master_rows if r["descals2024_total_ha"] > 0)
    n_zero_descals_prod = sum(1 for r in master_rows if r["is_palm_producing"] == 1 and r["descals2024_total_ha"] == 0)
    zero_cpo_pos_area = [
        {
            "kabupaten_geocode": r["kabupaten_geocode"],
            "province_name": r["province_name"],
            "kabupaten_name": r["kabupaten_name"],
            "total_tm_tbm_ha": round(r["total_tm_tbm_ha"], 2),
        }
        for r in master_rows
        if r["is_palm_producing"] == 0 and r["total_tm_tbm_ha"] > 0
    ]
    tot_cpo_master = sum(r["total_cpo_t"] for r in master_rows)
    tot_tm_master = sum(r["total_tm_ha"] for r in master_rows)
    tot_tbm_master = sum(r["total_tbm_ha"] for r in master_rows)
    tot_tr_master = sum(r["total_tr_ha"] for r in master_rows)

    off_cpo_5yr = sum(prov_5yr[(st, p)]["cpo_t"] for st in ("PR", "IND") for p in provs_38)
    off_tm_5yr = sum(prov_5yr[(st, p)]["tm_ha"] for st in ("PR", "IND") for p in provs_38)
    off_tbm_5yr = sum(prov_5yr[(st, p)]["tbm_ha"] for st in ("PR", "IND") for p in provs_38)

    # National sensitivity verification metrics (including consistent per-ha denominators & Track A 2%/4%/6%)
    prod_only = [r for r in master_rows if r["is_palm_producing"] == 1]
    tm_prod_nat = sum(r["total_tm_ha"] for r in prod_only)
    pl_prod_nat = sum(r["total_planted_ha"] for r in prod_only)
    lu_tm_nat = sum(r["total_tm_ha"] * float(r["coc_ha_trackB_25yr_primary_total_tco2_ha_yr"]) for r in prod_only)
    lu_pl_nat = sum(r["total_planted_ha"] * float(r["coc_ha_trackB_25yr_primary_total_tco2_ha_yr"]) for r in prod_only)
    nat_ffb_total = sum(r["total_ffb_t"] for r in prod_only)
    # Track A 2% and 6% exact national economic CPO via long_rows
    cpo_econ_long = {r["kabupaten_geocode"]: r for r in long_rows if r["allocation_track"] == "economic" and r["product"] == "CPO"}
    nat_cpo_total = sum(r["total_cpo_t"] for r in prod_only)
    ta2_cpo_nat = sum(r["total_cpo_t"] * float(cpo_econ_long[r["kabupaten_geocode"]]["coc_trackA_2pct_ipcc_peat_tco2e_t"]) for r in prod_only) / nat_cpo_total
    ta4_cpo_nat = sum(r["total_cpo_t"] * float(cpo_econ_long[r["kabupaten_geocode"]]["coc_trackA_4pct_ipcc_peat_tco2e_t"]) for r in prod_only) / nat_cpo_total
    ta6_cpo_nat = sum(r["total_cpo_t"] * float(cpo_econ_long[r["kabupaten_geocode"]]["coc_trackA_6pct_ipcc_peat_tco2e_t"]) for r in prod_only) / nat_cpo_total
    gadm_status_counts: dict[str, int] = defaultdict(int)
    for r in master_rows:
        gadm_status_counts[r["gadm_match_status"]] += 1

    audit = {
        "primary_method": "Track B (GHG Protocol LSRG Ch. 8 Eq. 8.3-8.4, AnP=25 yr, empirical mineral SOC proxy 20.8 t C/ha + IPCC 2013 Wetlands drained organic soil oxidation 43.34 t CO2/ha/yr)",
        "benchmark_method": "Track A (Searchinger et al. 2018 MOESM2 Sheets 5 & 5c exact 100-yr schedule and 4% discounting over t=0..99, mineral SOC on 1-f_peat + recurring drained organic soil oxidation)",
        "primary_yield_window": "2020-2024 (5-year ATAP moving average)",
        "kabupatens_total": len(master_rows),
        "kabupatens_producing": n_prod_kabs,
        "kabupatens_with_descals2024": n_descals_kabs,
        "kabupatens_producing_zero_descals_centroid_fallback": n_zero_descals_prod,
        "zero_cpo_positive_area_districts": zero_cpo_pos_area,
        "gadm_4_1_crosswalk_summary": dict(sorted(gadm_status_counts.items())),
        "long_product_rows": len(long_rows),
        "statistical_reconciliation_2020_2024_5yr_ma": {
            "master_514_cpo_t": round(tot_cpo_master, 2),
            "official_bps_5yr_cpo_t": round(off_cpo_5yr, 2),
            "cpo_diff_t": round(tot_cpo_master - off_cpo_5yr, 2),
            "master_514_tm_ha": round(tot_tm_master, 2),
            "official_bps_5yr_tm_ha": round(off_tm_5yr, 2),
            "tm_diff_ha": round(tot_tm_master - off_tm_5yr, 2),
            "master_514_tbm_ha": round(tot_tbm_master, 2),
            "official_bps_5yr_tbm_ha": round(off_tbm_5yr, 2),
            "master_514_tm_tbm_ha": round(tot_tm_master + tot_tbm_master, 2),
            "master_514_tr_ha": round(tot_tr_master, 2),
            "master_514_planted_ha": round(tot_tm_master + tot_tbm_master + tot_tr_master, 2),
        },
        "national_sensitivity_summary": {
            "tm_only_lu_coc_mtco2_yr": round(lu_tm_nat / 1e6, 3),
            "tm_only_per_ha_tco2_ha_yr": round(lu_tm_nat / tm_prod_nat, 3),
            "tm_only_cpo_econ_tco2e_t": round((lu_tm_nat / nat_ffb_total) * tracks["economic"]["CPO"], 3),
            "all_planted_lu_coc_mtco2_yr": round(lu_pl_nat / 1e6, 3),
            "all_planted_per_ha_tco2_ha_yr": round(lu_pl_nat / pl_prod_nat, 3),
            "all_planted_cpo_econ_tco2e_t": round((lu_pl_nat / nat_ffb_total) * tracks["economic"]["CPO"], 3),
            "trackA_2pct_cpo_econ_tco2e_t": round(ta2_cpo_nat, 3),
            "trackA_4pct_cpo_econ_tco2e_t": round(ta4_cpo_nat, 3),
            "trackA_6pct_cpo_econ_tco2e_t": round(ta6_cpo_nat, 3),
        },
        "industrial_allocation_fallbacks": prov_ind_fallback_log,
        "allocation_audit": alloc_audit,
        "national_headline_summary": nat_row,
    }
    audit_path = OUT_DIR / "national_coc_reconciliation_audit.json"
    audit_path.write_text(json.dumps(audit, indent=2) + "\n", encoding="utf-8")

    print(f"Wrote {master_path} ({len(master_rows)} rows, {n_prod_kabs} producing)")
    print(f"Wrote {long_path} ({len(long_rows)} rows = {n_prod_kabs} kabs x 4 tracks x {len(PRODUCTS)} products)")
    print(f"Wrote {summary_path} ({len(summary_rows)} rows = 38 provinces + INDONESIA)")
    print(f"Wrote {audit_path}")
    print(f"\nRECONCILIATION CHECK (5-yr 2020-2024): CPO diff = {tot_cpo_master - off_cpo_5yr:+.2f} t | TM diff = {tot_tm_master - off_tm_5yr:+.2f} ha")
    print("\n=== INDONESIA NATIONAL HEADLINE (2020-2024 5-YR MA | TRACK B 25-YR PRIMARY) ===")
    for k in [
        "total_tm_ha", "total_tbm_ha", "total_tm_tbm_ha", "producing_tm_tbm_ha", "total_cpo_t", "total_ffb_t",
        "descals2024_total_ha", "descals2024_peat_ha", "peat_share_tm_tbm_wtd",
        "yield_ffb_5yr_tm_tbm_t_ha", "yield_ffb_5yr_tm_only_t_ha",
        "lu_coc_trackB_25yr_biomass_dom_min_soc_mtco2_yr", "lu_coc_drained_organic_soil_ipcc_mtco2_yr",
        "lu_coc_trackB_25yr_primary_total_mtco2_yr", "lu_coc_trackB_25yr_sea_subsidence_peat_total_mtco2_yr",
        "lu_coc_trackA_4pct_ipcc_peat_total_mtco2_yr",
        "coc_ha_trackB_25yr_biomass_dom_min_soc_tco2_ha_yr", "coc_ha_drained_organic_soil_ipcc_tco2_ha_yr",
        "coc_ha_trackB_25yr_primary_total_tco2_ha_yr", "coc_ha_trackB_25yr_sea_subsidence_peat_total_tco2_ha_yr",
        "coc_ha_trackA_4pct_ipcc_peat_total_tco2_ha_yr",
        "coc_ffb_trackB_25yr_biomass_dom_min_soc_tco2e_t", "coc_ffb_drained_organic_soil_ipcc_tco2e_t",
        "coc_ffb_trackB_25yr_primary_total_tco2e_t", "coc_ffb_trackB_25yr_sea_subsidence_peat_total_tco2e_t",
        "coc_ffb_trackB_25yr_primary_tm_only_tco2e_t", "coc_ffb_trackA_4pct_ipcc_peat_total_tco2e_t",
        "coc_cpo_econ_tb25_primary_tco2e_t", "coc_cpo_econ_tb25_sea_subsidence_peat_tco2e_t",
        "coc_cpo_econ_tb25_primary_tm_only_tco2e_t", "coc_cpo_econ_ta4_ipcc_tco2e_t",
        "coc_cpo_energy_tb25_primary_tco2e_t", "coc_cpo_mass_tb25_primary_tco2e_t",
        "coc_fame_econ_tb25_primary_gco2e_mj", "coc_fame_hybrid_tb25_primary_gco2e_mj",
        "coc_fame_energy_tb25_primary_gco2e_mj", "coc_fame_mass_tb25_primary_gco2e_mj",
    ]:
        print(f"  {k:<54} = {nat_row[k]}")


if __name__ == "__main__":
    main()
