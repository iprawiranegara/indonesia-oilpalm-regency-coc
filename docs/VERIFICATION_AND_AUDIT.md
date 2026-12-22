# Verification and audit receipt

All derived CSV tables, reconciliation JSON logs, and the 8-sheet live-formula Excel workbook in `outputs/` are built reproducibly by `scripts/build_national_514_coc.py` and `scripts/build_coc_workbook.py` and verified by `scripts/verify_release.py`.

---

## 1. Statistical reconciliation (514 kabupatens vs official 2020–2024 ATAP)

| National 5-year (2020–2024) indicator | Master 514-kabupaten sum | Official BPS/Ditjenbun status-sum mean (`PR+PBN+PBS`) | Residual (vs status sum) | Independent `ALL`-status panel residual | Status |
|---|---:|---:|---:|---:|---|
| Mature area (`TM`, ha) | 12,519,559.60 | 12,519,559.60 | `0.00 ha` | `-0.80 ha` (vs `12,519,560.40`) | PASS |
| Immature area (`TBM`, ha) | 2,192,316.40 | 2,192,316.40 | `0.00 ha` | `+1.40 ha` (vs `2,192,315.00`) | PASS |
| Primary land denominator (`TM + TBM`, all 514, ha) | 14,711,876.00 | 14,711,876.00 | `0.00 ha` | `+0.60 ha` (vs `14,711,875.40`) | PASS |
| Producing-district `TM + TBM` (253 producing, ha) | 14,711,840.26 | — | Excludes `35.74 ha` across 3 zero-CPO districts | — | PASS |
| Damaged/unproductive (`TTM/TR`, ha) | 585,846.20 | 585,846.20 | `0.00 ha` | `+1.00 ha` (vs `585,845.20`) | PASS |
| CPO production (t/yr) | 46,040,699.80 | 46,040,699.80 | `0.00 t` | `-0.20 t/yr` (vs `46,040,700.00`) | PASS |
| Implied FFB @ `0.217` OER (t/yr) | 212,169,123.5 | 212,169,123.5 | `0.0 t` | `-0.9 t/yr` | PASS |

- **Historical source-audit note (`data/processed/bps_ditjenbun_2016_2025_audit.json`):** All 2018–2025 post-reconciliation years reconcile cleanly (`diff = 0`). Two pre-reconciliation 2016 producer-status checks outside the 2020–2024 baseline record provincial-sum versus national-total differences in the published 2016 BPS edition (`-1,152 t` for `PBN` and `+2,499 t` for `PBS`; cause not documented in the source volume).
- **2020 and 2022 kabupaten smallholder (`PR`) table checks (`data/processed/ditjenbun_2020_2022_2024_kabupaten_audit.json`):** `0` unmatched rows across both editions; kabupaten sums reconcile to published national `PR` totals within `5 t` CPO in 2020 (`0.00003%`) and `1 t` CPO in 2022 (`0.000006%`).
- **2025 official OER empirical verification (`MultiYear_Yields_2016_2025`):** Official 2025 ATAP CPO (`47,236,624 t`) divided by official 2025 ATAP FFB (`219,884,298 t`) equals **`0.21482`** (`-1.00%` relative to the `0.217` benchmark; PBN `0.23106`, PBS `0.21393`, PR `0.21439`).
- **GADM 4.1 crosswalk uniqueness:** `497` unique non-blank `gid_2_gadm41` identifiers across 514 districts (`0` duplicate collisions; `17` post-GADM-4.1 splits explicitly blank with `gadm_match_status = unmatched_post_gadm41_split`).

---

## 2. Co-product allocation conservation and PACT v3.0 screening

Every allocation track conserves exactly 100.000000% of upstream farm-gate FFB land COC across all exiting commercial products at every processing gate (`|sum - 1.0| < 1e-12` in `national_coc_reconciliation_audit.json`), and `scripts/verify_release.py` independently recomputes Gate 1–3 conservation directly from `outputs/indonesia_kabupaten_514_coc_products_long.csv` across all `1,012` district × track combinations (`max gate err < 1e-3`, bounded solely by 4-decimal CSV display rounding):

| Allocation track | Gate 1 (Mill + KCP) | Gate 2 (Refineries) | Gate 3 (Biodiesel) | Status |
|---|---:|---:|---:|---|
| 1. Economic (Primary — PACT v3.0) | `1.000000000000` | `1.000000000000` | `1.000000000000` | PASS |
| 2. Hybrid (Econ → Energy at Stage 3) | `1.000000000000` | `1.000000000000` | `1.000000000000` | PASS |
| 3. Full-Chain Energy (LHV) | `1.000000000000` | `1.000000000000` | `1.000000000000` | PASS |
| 4. Full-Chain Mass | `1.000000000000` | `1.000000000000` | `1.000000000000` | PASS |

**WBCSD PACT Methodology v3.0 §3.3.1.4 total-value ratios (max/min boundary revenue; economic-allocation trigger `> 5.0:1`):**
- Stage 1 (Mill + KCP): `90.39 : 1`
- Stage 2a (CPO Refining): `24.46 : 1`
- Stage 2b (PKO Refining): `31.37 : 1`
- Stage 3 (Transesterification): `23.96 : 1`

---

## 3. Excel workbook audit (`outputs/Indonesia_OilPalm_Regency_COC_v1.xlsx`)

Audited on the exact headless LibreOffice-recalculated deliverable (`outputs/Indonesia_OilPalm_Regency_COC_v1.xlsx`):

| Check | Result | Target | Status |
|---|---|---|---|
| Sheet count and visibility | `8` sheets, `0` hidden sheets/columns/rows | All visible | PASS |
| Total live Excel formulas | `24,177` | Live formulas on all derived outputs | PASS |
| Formula error cells (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`) | `0` | `0` | PASS |
| Missing cached formula results (`data_only=True` `None`) | `0` | `0` | PASS |
| Automated `Checks` sheet (`CHK-01`..`CHK-27` + `MASTER GATE`) | `28 / 28 TRUE` (including single-source `B30 = C15` OER and `D41 = C16` FAME LHV links) | All `TRUE` | PASS |
| Comments, external links, `customXml`, `webextensions`, `absPath` | `0` | `0` | PASS |
| National CSV-vs-XLSX parity (builder checks: 8 metrics incl. Track B & Track A) | Max delta `0.0135` g/MJ FAME (`0.0002` Mt `LU_COC`, `0.0003` t/t Track B CPO, `0.00006` t/t Track A CPO) | Within rounding tolerances | PASS |
| Full district × product CSV-vs-XLSX parity (`2,783` district-by-product cells + `253` FAME g/MJ cells = `3,036` cells) | Max relative diff `0.0099%` (`0.000047` abs at `9401/PKS`, pure 4-decimal CSV display rounding) | `< 0.05%` relative | PASS |
| Dynamic perturbation Probe 1 (`AnP: 25 → 20 yr` on scratch copy) | Pool 1 scaled `405.550 → 506.937 Mt/yr` (`1.250000×`); Pool 2 stayed `94.118 → 94.118 Mt/yr` (`1.000000×`) | Exact `1.250000` / `1.000000` | PASS |
| Dynamic perturbation Probe 2 (`OER: 0.217 → 0.214825` 2025 BPS ratio) | `B30` followed `C15` (`0.214825`); National Econ CPO shifted `9.3107 → 9.2973 t CO₂e/t`; Master Gate `F31 = TRUE` | Single-source OER + `TRUE` | PASS |
| Dynamic perturbation Probe 3 (`LHV_FAME: 37.0 → 38.0 MJ/kg`) | `D41` followed `C16` (`38.00`); Econ FAME `244.29 → 237.86 g/MJ` (`37/38×`); Energy FAME `8.6194 → 8.6289 t/t`; Master Gate `F31 = TRUE` | Single-source LHV + `TRUE` | PASS |
| PDF visual layout check (LibreOffice export rendered to PNG) | Clean page breaks on `README_Metadata`, `Parameters_and_Allocation`, and `Checks`; zero `###` overflow; zero clipped cells | Visually clean | PASS |
| Native desktop Microsoft Excel open & full recalculation check | Verified in Microsoft Excel 16.0 (`Build 20625`, `CalculateFullRebuild()` on disposable copy): `24,177` formulas, `0` errors, `28/28` `Checks` `TRUE` (`F31 = TRUE`), `0` tolerance failures vs LibreOffice cached values across all `24,177` formula cells (`17,692` numeric, `28` bool, `6,457` str; `max_abs = 4.172e-07`, `max_rel = 1.118e-07` at `Checks!D16`), all 3 dynamic perturbation probes (`AnP`, `OER`, `LHV_FAME`) passed with `F31 = TRUE`, clean native `.SaveAs` | Tolerance parity (`< 1e-6`), `0` errors, `28/28` `TRUE` | PASS |

---

## 4. Release hygiene, scanner scope, and checksums

`scripts/verify_release.py` performs four independent verification layers:

1. **Structural and numerical gate (`verify_deliverables`):** Checks exact table sizes, `gid_2_gadm41` uniqueness, blank `peat_share` on non-producers, unique `(kabupaten_geocode, allocation_track, product)` keys across all `11,132` long rows, direct Gate 1–3 conservation recomputation from `long_rows` across all `1,012` district-track combinations, all `27` `Checks` assertions plus `MASTER GATE`, and full `3,036`-cell district-product + FAME parity against `Kabupaten_11Products_Econ`.
2. **Release leak scan (`scan_repository`):** Scans every tracked text file (`.md`, `.py`, `.yaml`, `.yml`, `.json`, `.csv`, `.cff`, `.txt`, `.toml`, `.lock`, `LICENSE`, `.gitignore`), excluding only `scripts/verify_release.py` itself, plus every XLSX cell value (exempting valid spreadsheet cell coordinates inside formulas) and every non-worksheet XML/rels part inside the XLSX package (`docProps/*`, `xl/workbook.xml`, `xl/sharedStrings.xml`, `_rels/*`), along with `absPath`, `customXml/`, and `xl/webextensions/` checks across all XML members.
3. **Manifest verification (`--verify-manifest`):** Confirms exact byte size and SHA-256 digest of every tracked deliverable listed in `outputs/MANIFEST_SHA256.json`.
4. **Negative-probe self-test (`--self-test`):** Confirms injected text leaks, an injected XLSX `docProps/core.xml` metadata leak, a single corrupted district-product CSV cell (`1101` economic CPO mutated to `9999`), and a tampered manifest file all fail with non-zero exit.
