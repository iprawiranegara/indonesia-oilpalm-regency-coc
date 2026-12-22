# Data sources and provenance

Every statistical observation, spatial layer, carbon stock, conversion factor, and commodity price traces to an external publication, public database, or official statistical table. Source editions, available table locators, spatial resolutions, schema requirements, trade-code comparisons, and third-party download locations follow below.

---

## 1. Official Indonesian oil palm statistics (BPS and Ditjenbun)

All area (`TBM`, `TM`, `TTM/TR`, total planted) and CPO/FFB production series use official final (*Angka Tetap*, ATAP) figures, excluding preliminary (*Angka Sementara*, ASEM) and estimated (*Angka Estimasi*, AE) releases.

| Coverage | Edition / decree | Exact tables used | Role in pipeline |
|---|---|---|---|
| 2016–2017 provincial panel (34 provinces; ALL, PBN, PBS, PR) | BPS *Statistik Kelapa Sawit Indonesia 2017 & 2018* | National and provincial area/production tables by producer status | Historical context before *SK Mentan 833/2019* area reconciliation (`MultiYear_Yields_2016_2025`). |
| 2018–2023 provincial panel (34 provinces; ALL, PBN, PBS, PR) | BPS *Statistik Kelapa Sawit Indonesia 2019, 2020, 2021, 2022, 2023* | Provincial area and CPO production tables by status | Post-reconciliation multi-year series; forms 2020–2023 of primary 5-year moving average. |
| 2024 provincial & 514-kabupaten smallholder (`PR`) | Ditjenbun *Statistik Perkebunan Unggulan Nasional 2024–2026, Jilid I* | Tables **1.15** (ALL), **1.18** (`PR`), **1.22** (`PBN`), **1.25** (`PBS`) for 38-province ATAP 2024; Table **1.19** for kabupaten `PR` ATAP 2024 | 2024 baseline, 38-province Papua successor split weights, and 2024 smallholder district profile. |
| 2020 & 2022 kabupaten smallholder (`PR`) | Ditjenbun *Statistik Perkebunan Unggulan Nasional 2020–2022* & *2022–2024* | Table 1.17 (2020 ATAP `PR`) and Table 1.18 (2022 ATAP `PR`) | Multi-year smallholder district profile reconciled to exact 2020–2024 and 2022–2024 provincial means. |
| 2025 provincial CPO & FFB (38 provinces; ALL, PBN, PBS, PR) | BPS *Statistik Tanaman Perkebunan Tahunan Indonesia 2025* & SK Dirjenbun No. 188/2026 | 2025 ATAP area, CPO, and FFB production tables by status | 10-year series endpoint and independent verification of implied national OER (`0.21482` vs `0.217` default). |

---

## 2. Geospatial layers (not redistributed raw)

Because raw 10 m satellite tiles and national vector layers exceed repository size limits, the processed 514-kabupaten overlay is distributed in `data/processed/national_514_spatial_overlay.csv` (under `CC BY-NC 4.0`), while `scripts/extract_national_514_spatial.py` reproduces the overlay from the original third-party files:

| Layer | Resolution / CRS / count | Scope, encoding, and required attributes | Official source / DOI & license |
|---|---|---|---|
| **The TreeMap (2026) Global oil palm expansion 2001–2024 (v1.1)** | 10 m raster, `EPSG:4326` (207 GeoTIFF tiles intersecting Indonesia) | 6-digit integer pixel code `ABFFYY`: `A = pixel // 100000` (`1` = industrial estate, `2` = smallholder); `YY = pixel % 100` (`15` pools plantings established through 2015; `16..24` = annual expansion 2016–2024; `YY >= 21` = 2021–2024 young stands). Files: `grid/Grid_OPExpansion_2001-2024.shp` (`ID`) and `tiles/Global_OPExpansion_2001-2024_ID-*.tif`. Column names retain `descals2024_*` for schema continuity. | Zenodo: <https://doi.org/10.5281/zenodo.20747717> (**CC BY-NC 4.0**) |
| **Indonesian peatland extent** | Vector polygons, `EPSG:4326` (1,524 features) | Ministry of Agriculture / Global Forest Watch national peatland mask (`gfw_indonesia_peat_lands.geojson`, `layer_revi = "gambut"`). Script reads polygon `geometry` only to rasterize a binary peat mask. | Global Forest Watch: <https://data.globalforestwatch.org/datasets/gfw::indonesia-peat-lands/> |
| **Indonesian 514-kabupaten boundaries** | Admin 2 polygons, `EPSG:4326` (514 features) | 38-province / 514-*kabupaten*/*kota* 2024 BPS/BIG boundaries (Trase Indonesia palm oil kabupaten layer `spatial-metrics-indonesia-palm-oil-oil_palm_ha_kabupaten.geojson`). Script requires properties `province_geocode`, `kabupaten_geocode`, `province_name`, `kabupaten_name`, and `geometry`. Paired 1:1 with GADM 4.1 (`497` unique `GID_2`, `17` blank post-GADM-4.1 splits). | Trase (<https://trase.earth/>); BPS/BIG (<https://www.bps.go.id/>); GADM 4.1 (<https://gadm.org/>) |
| **Searchinger et al. (2018) `EDfig3` & `EDfig4`** | 0.5° global ASCII grids, `EPSG:4326` | `41586_2018_757_MOESM3_ESM.zip`: total potential native vegetation carbon (t C/ha); `41586_2018_757_MOESM4_ESM.zip`: top-1 m native soil carbon (t C/ha). | *Nature* 564:249–253 Supplementary Data: <https://doi.org/10.1038/s41586-018-0757-z> |
| **WRI GCSC Admin 2 yield comparator** *(optional)* | Admin 2 CSV (`yield_factor_gadm2.csv`) | MapSPAM 2020 v2 oil palm (`crop == "OILP"`) yield (`yield_mt`, t FFB/ha/yr) keyed by `GID_2`. | WRI GCSC: <https://github.com/wri/GCSC> |

---

## 3. Carbon stocks, peat oxidation, and processing parameters

| Parameter group | Value(s) | Exact source locator |
|---|---|---|
| Native primary forest carbon (`AGB + BGB + DOM`) | Island-specific dryland (`166.97–244.21 t C/ha`) and swamp (`148.00–236.17 t C/ha`) | MoEF (2022) Second FREL, Appendix D. |
| Oil palm standing carbon (`C_prod`, full pool) | `60.0 t C/ha` | Searchinger et al. (2018) `MOESM2_ESM.xlsx`, Sheet 5 cell E179. |
| Mineral SOC loss proxy (`0–30 cm`) | `20.8 t C/ha` (`40% × 52 t C/ha` LAC reference) | Extrapolated proxy: top-10 cm remaining-SOC fraction (`0.6 ± 0.1`, van Straaten et al. 2015: Fig. S6; corroborated by Finstad et al. 2020) applied to IPCC (2019: Vol. 4 Ch. 2 Table 2.3) `0–30 cm` tropical wet LAC stock (`52 t C/ha`). |
| Zero mineral SOC loss comparator | `0.0 t C/ha` (`F_LU = 1.01`, no loss credit) | IPCC (2019) Vol. 4 Ch. 5 Table 5.5 (tropical wet perennial tree crop). |
| Drained organic soil (peat) primary EF | `43.34 t CO₂/ha/yr` (`11.0 + 0.82 t C/ha/yr × 44/12`, CO₂ + DOC) | IPCC (2014) 2013 Wetlands Supplement, Ch. 2 Tables 2.1 & 2.2. |
| Drained organic soil high-oxidation sensitivity (no separate DOC added) | `63.15 t CO₂/ha/yr` (unweighted mean of 14 published SEA subsidence carbon-loss estimates = `17.2227 t C/ha/yr × 44/12`; range `29.87–119.0 t CO₂/ha/yr`) | Unweighted mean of the 14 published oil-palm peat subsidence estimates in Table 3.1 below (DID & LAWOO 1996 [2] and Maswar 2011 PhD thesis [1] via Couwenberg & Hooijer 2013: Table 3; Othman et al. 2011: Tables 5–9 [5]; Couwenberg & Hooijer 2013: Table 3 [2]; Hooijer et al. 2012: Table 2 [4 overlapping measured and calculated horizons]). Subsidence estimates integrate total net peat carbon loss; applying `63.15 t CO₂/ha/yr` with no separate off-site DOC addition is a modelling assumption. Compare Hooijer et al. (2012: abstract & Table 2) combined *Acacia* + oil palm post-5-yr mean (`73 t CO₂/ha/yr`) vs oil palm alone at year 18 (`78 t CO₂/ha/yr`), and Searchinger et al. (2018: p. 6, `55.0 t CO₂/ha/yr`). |
| Track A tropical-forest decay & 4% discounting | Exact 100-year schedules (`t = 0..99`) in `data/processed/searchinger_2018_moesm2_5c_decay_schedule.csv` (**CC BY-SA 4.0**); `d = 0.04` (`0.02`/`0.06` sens.); `PV_bio = 0.836994`, `PV_soil = 0.809524`, `denom = 25.4852` at 4% | Searchinger, T. D., Wirsenius, S., Beringer, T., and Dumas, P. (2018) `41586_2018_757_MOESM2_ESM.xlsx` (**CC BY-SA 4.0**, <https://creativecommons.org/licenses/by-sa/4.0/>), Sheets 2, 5 (`D68:G68`) & 5c (`B15:CW15`, `B23:CW23`); `MOESM1` Table S3. |
| Mill/KCP, refinery, and FAME mass balances & LHVs | `OER = 0.217`, `PKO = 0.0234`, `PKM = 0.02826`, `PKS_exit = 0.0205036`; `RBDPO = 0.950`, `PFAD = 0.045`; `RBDPKO = 0.955`, `PKFAD = 0.040`; `FAME = 1.000`, `Glyc = 0.100`; LHV `37.0 / 17.32 / 17.30 / 16.0 MJ/kg` | Searchinger et al. (2018) `MOESM2` Sheet 6; Edwards et al. (2019) JRC115952 Table 217; EU RED II Annex III; BPS 2020–2024 PKS exports (HS `14049091`) & 2025 ATAP OER cross-check. |

### Table 3.1 Individual Southeast Asian drained oil-palm peat subsidence estimates (`63.15 t CO₂/ha/yr` mean)

| # | Source citation | Site / region | Drainage horizon & basis | Annual carbon loss (t C/ha/yr) | Annualized $\text{CO}_2$ equiv. (t $\text{CO}_2$/ha/yr) |
|---:|---|---|---|---:|---:|
| 1 | DID & LAWOO (1996) via Couwenberg & Hooijer (2013: Table 3) | Western Johor, Peninsular Malaysia | `>12 yr` (measured) | 12.00 | 44.00 |
| 2 | DID & LAWOO (1996) via Couwenberg & Hooijer (2013: Table 3) | Western Johor, Peninsular Malaysia | `>28 yr` (measured) | 16.00 | 58.67 *(58⅔)* |
| 3 | Maswar (2011) PhD thesis via Couwenberg & Hooijer (2013: Table 3) | West Aceh, Sumatra | `>15 yr` (measured) | 20.40 | 74.80 |
| 4 | Othman et al. (2011: Tables 5–9) | Sessang, Sarawak | `2–9 yr` (measured) | 10.09 | 37.01 |
| 5 | Othman et al. (2011: Tables 5–9) | Sessang, Sarawak | `4–11 yr` (measured) | 10.79 | 39.58 |
| 6 | Othman et al. (2011: Tables 5–9) | Sessang, Sarawak | `6–13 yr` (measured) | 11.84 | 43.42 |
| 7 | Othman et al. (2011: Tables 5–9) | Sessang, Sarawak | `9–16 yr` (measured) | 8.15 | 29.87 |
| 8 | Othman et al. (2011: Tables 5–9) | Sessang, Sarawak | `9–16 yr` (measured) | 9.25 | 33.92 |
| 9 | Couwenberg & Hooijer (2013: Table 3, site `5OP`) | Jambi, Sumatra | `4–7 yr` (measured) | 17.60 | 64.53 *(64 8/15)* |
| 10 | Couwenberg & Hooijer (2013: Table 3, site `19OP`) | Jambi, Sumatra | `15–20 yr` (measured) | 15.90 | 58.30 |
| 11 | Hooijer et al. (2012: Table 2, oil palm) | Sumatra | `0–18 yr` (measured) | 32.45 | 119.00 |
| 12 | Hooijer et al. (2012: Table 2, oil palm) | Sumatra | `18 yr` / `6–18 yr` (measured) | 21.27 | 78.00 |
| 13 | Hooijer et al. (2012: Table 2, oil palm) | Sumatra | `0–25 yr` (calculated; overlaps `0–18 yr`) | 29.73 | 109.00 |
| 14 | Hooijer et al. (2012: Table 2, oil palm) | Sumatra | `0–50 yr` (calculated; overlaps `0–18 yr`) | 25.64 | 94.00 |
| — | **Unweighted mean (14 estimates)** | **Southeast Asia** | **Mixed measured & calculated horizons** | **17.2227** | **63.15** |

---

## 4. Eight-digit BPS FOB export prices and 6-digit UN Comtrade comparison

All economic allocation prices derive from Indonesia's pure 8-digit Harmonized System (HS) FOB export volumes and values (`USD / tonne = val_usd / vol_t`, where `vol_t` is stored in tonnes) compiled in `data/processed/bps_8digit_palm_fob_2020_2024.json` and cross-checked against UN Comtrade 6-digit Indonesia and Malaysia series in `data/processed/reference_prices_2020_2024.csv`.

| Product | Pure 8-digit HS code | Matched years | 2020 | 2021 | 2022 | 2023 | 2024 | Unweighted mean (USD/t) | Total exported (kt) | Comparison with 6-digit UN Comtrade |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|---|
| CPO | `15111000` | 2020–2024 (5 yr) | 661.5 | 1,076.6 | 984.8 | 849.6 | 905.4 | **895.58** | 19,764.6 | Matches UN Comtrade `151110` (`$895.6/t`). |
| PKO | `15132110` | 2020–2024 (5 yr) | 809.9 | 1,428.0 | 1,103.6 | 962.3 | 1,101.4 | **1,081.05** | 536.3 | Matches UN Comtrade `151321` (`$1,081.4/t`). |
| PKM | `23066010+23066090` | 2020–2024 (5 yr) | 138.8 | 208.2 | 195.3 | 158.6 | 137.8 | **167.73** | 25,699.0 | Matches UN Comtrade `230660` (`$167.7/t`). |
| PKS | `14049091` | 2020–2024 (5 yr) | 94.5 | 98.2 | 102.7 | 117.7 | 111.2 | **104.86** | 21,751.1 | Isolated at 8-digit HS (`140490` combines other plant products). |
| RBDPO | `15119020` | 2020, 2022–2024 (4 yr) | 666.4 | — | 1,161.8 | 870.2 | 912.1 | **902.62** | 23,055.2 | Isolates pure RBDPO; 6-digit `151190` combines olein & stearin (`$928.8/t`). |
| PFAD | `38231920` | 2020, 2022–2024 (4 yr)* | 607.2 | *(946.7)* | 980.0 | 738.8 | 789.6 | **778.89** | 7,012.8 | Isolates pure PFAD; 6-digit `382319` pools PFAD, PKFAD, and oleochemicals (`$904.1/t`). |
| RBDPKO | `15132995` | 2020, 2022–2024 (4 yr) | 761.0 | — | 1,422.8 | 910.5 | 1,162.8 | **1,064.30** | 3,897.2 | Isolates pure RBDPKO; 6-digit `151329` combines PK olein/stearin (`$1,156.8/t`). |
| PKFAD | `38231930` | 2020, 2022–2024 (4 yr)* | 557.2 | *(915.5)* | 1,091.2 | 718.6 | 873.2 | **810.06** | 502.3 | Isolates pure PKFAD from composite 6-digit `382319`. |
| FAME | `38260021+38260022` | 2020–2024 (5 yr) | 742.8 | 1,082.9 | 1,064.0 | 938.9 | 1,013.5 | **968.43** | 1,029.8 | Excludes petroleum-blended biodiesel (`38260090`). |
| Crude Glycerine | `15200010` | 2020–2024 (5 yr) | 215.2 | 509.2 | 684.4 | 284.6 | 327.8 | **404.23** | 3,984.1 | Excludes glycerol waters and lyes (`15200090`). |

*\*Note: The collected 8-digit series for RBDPO (`15119020`) and RBDPKO (`15132995`) spans four years (2020 and 2022 from the collected even-year Ditjenbun editions; 2023–2024 from the BPS Exim portal) and contains no 2021 observation. Although PFAD and PKFAD have complete five-year records (`$812.5/t` and `$831.1/t`), Stage 2a and Stage 2b use the same four available years (`2020` and `2022–2024`, giving `$778.89/t` for PFAD and `$810.06/t` for PKFAD) so neither refinery boundary compares a five-year distillate mean against a four-year refined-oil mean.*
