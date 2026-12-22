# Data dictionary

All CSV tables in `outputs/` use UTF-8 encoding, comma delimiters, and Unix (`LF`) line endings. Every column below lists its exact name, unit, denominator, join key, and missing-value rule.

## Missing-value, join-key, and formatting conventions

- **Primary key and GADM 4.1 crosswalk:** Official 2024 Indonesian BPS/BIG 4-digit `kabupaten_geocode` is the sole primary key across all 514 districts. GADM Version 4.1 identifiers (`gid_0`, `gid_1_gadm41`, `gid_2_gadm41`) are mapped strictly 1:1 (`497` unique non-blank `GID_2` codes, zero duplicate collisions) alongside a `gadm_match_status` flag (`exact_1to1`: 452; `historical_province_gid1_1to1`: 26; `historical_parent_boundary_1to1`: 15; `renamed_1to1`: 4; `unmatched_post_gadm41_split`: 17 post-GADM-4.1 administrative splits left explicitly blank to avoid wrong-jurisdiction joins).
- **CSV missing values and zeroes:** Non-producing districts (`is_palm_producing = 0`), including 25 non-producing districts with small mapped satellite palm pixels, carry empty strings (`""`) in `peat_share`, yields, and all COC columns (raw mapped pixel areas remain visible in `descals2024_*_ha`). Undefined ratios and unpopulated optional comparator columns (`gcsc_mapspam_oilp_yield_t_ha` when `--gcsc-yield-csv` is omitted) are empty strings (`""`). In area and production columns, `0` records an observed zero; in `peat_share`, however, `0.0` occurs in two distinct cases governed by `spatial_basis`: `136` producing districts with zero mapped oil palm on peat (`descals2024_palm_pixels`), and `16` minor producing districts with no mapped oil palm pixels where the model assigns an assumed `0.0` (`centroid_fallback_zero_descals`). Filter `spatial_basis == "descals2024_palm_pixels"` to exclude assumed zeroes from mapped zero-peat subsets.
- **Zero-CPO districts with residual area:** Three districts (`7605` Majene, `7306` Gowa, and `7471` Kota Kendari) report zero 5-year CPO production alongside `35.74 ha` combined `TM + TBM` area (`0.00024%` of national area). Total area columns (`total_tm_tbm_ha = 14,711,876.0 ha`) reconcile to the full 514-district BPS total, while provincial and national per-hectare COC and yield denominators restrict to the 253 producing districts (`producing_tm_tbm_ha = 14,711,840.3 ha`) so numerator and denominator span the identical district set.
- **Excel workbook (`Indonesia_OilPalm_Regency_COC_v1.xlsx`):** Non-producing districts display em dashes (`—`) in peat share, yield, and COC cells while keeping numeric zero (`0`) inside dedicated `SUMIFS` helper columns (`BC:BH` on `Kabupaten_514_Master`) so provincial and national aggregations remain exact.

---

## 1. `outputs/indonesia_kabupaten_514_coc_master.csv`

514 rows (all official Indonesian *kabupatens* and *kotas* across 38 provinces; `253` producing, `261` non-producing) × 71 columns. Statistical input columns (`pr_*_ha`, `pr_cpo_t`, `ind_*_ha`, `ind_cpo_t`) are stored at 6-decimal precision so CSV and workbook calculations agree without rounding drift.

### 1.1 Administrative identity, classification, and spatial basis (columns 1–12)

| Column | Type | Unit / values | Definition |
|---|---|---|---|
| `province_geocode` | string | 2-digit code | Official 2024 BPS/BIG province code (`11`–`96`). |
| `kabupaten_geocode` | string | 4-digit code | Official 2024 BPS/BIG *kabupaten* / *kota* primary key (`1101`–`9671`). |
| `province_name` | string | text | Official 38-province name (uppercase). |
| `kabupaten_name` | string | text | Official *kabupaten* / *kota* name (uppercase). |
| `island_frel` | string | 7 regions | MoEF (2022) Second FREL island region (`Sumatra`, `Kalimantan`, `Sulawesi`, `Papua`, `Maluku`, `Java`, `Bali_Nusa_Tenggara`). |
| `gid_0` | string | `IDN` | ISO 3166-1 alpha-3 country code (GADM 4.1). |
| `gid_1_gadm41` | string | GADM code | GADM 4.1 Admin 1 identifier (blank for 17 unmatched splits). |
| `gid_2_gadm41` | string | GADM code | Unique 1:1 GADM 4.1 Admin 2 identifier (`497` unique codes; blank for 17 post-GADM-4.1 splits). |
| `gadm_match_status` | string | enum | Crosswalk provenance (`exact_1to1`, `historical_province_gid1_1to1`, `historical_parent_boundary_1to1`, `renamed_1to1`, or `unmatched_post_gadm41_split`). |
| `is_palm_producing` | int | `0` or `1` | `1` when 5-year mean CPO > 0 and `TM + TBM` > 0 (`253` districts); `0` otherwise (`261` districts). |
| `ind_allocation_method` | string | enum | Method used to disaggregate provincial `PBN + PBS` estate totals (`descals2024_industrial`, `descals2024_total_fallback`, `ditjenbun_pr_area_fallback`, or `none`). All 253 producing districts used `descals2024_industrial`. |
| `spatial_basis` | string | enum | Pixel basis for peat share and Track A native carbon: `descals2024_palm_pixels` (`237` producing districts: `101` with `peat_share > 0`, `136` with mapped `peat_share = 0.0`), `centroid_fallback_zero_descals` (`16` minor producing districts assigned assumed `peat_share = 0.0`), or `non_producing` (`261` districts with blank `peat_share`). |

### 1.2 Reconciled 5-year (2020–2024) district areas and production (columns 13–29)

Provincial totals follow official BPS/Ditjenbun five-year ATAP means. District values below are statistical estimates combining reconciled three-census smallholder (`PR`) district records with spatially disaggregated provincial estate (`PBN + PBS`) totals.

| Column | Type | Unit | Definition |
|---|---|---|---|
| `pr_tbm_ha`, `pr_tm_ha`, `pr_tr_ha`, `pr_total_ha` | float | ha | Reconciled 5-year (2020–2024) smallholder (`PR`) immature (`TBM`), mature (`TM`), damaged (`TR`), and total planted area. |
| `pr_cpo_t` | float | t CPO/yr | Reconciled 5-year (2020–2024) smallholder (`PR`) CPO production. |
| `ind_tbm_ha`, `ind_tm_ha`, `ind_tr_ha`, `ind_total_ha` | float | ha | Spatially disaggregated 5-year (2020–2024) industrial estate (`PBN + PBS`) `TBM`, `TM`, `TR`, and total planted area. |
| `ind_cpo_t` | float | t CPO/yr | Spatially disaggregated 5-year (2020–2024) industrial estate (`PBN + PBS`) CPO production. |
| `total_tbm_ha`, `total_tm_ha`, `total_tr_ha` | float | ha | Combined `PR + PBN + PBS` 5-year `TBM`, `TM`, and `TR` area. |
| `total_tm_tbm_ha` | float | ha | Primary LSRG land-occupation area denominator (`total_tm_ha + total_tbm_ha`). |
| `total_planted_ha` | float | ha | Full declared planted area (`total_tm_ha + total_tbm_ha + total_tr_ha`). |
| `total_cpo_t` | float | t CPO/yr | Combined 5-year CPO production (`pr_cpo_t + ind_cpo_t`). |
| `total_ffb_t` | float | t FFB/yr | Combined 5-year FFB output (`total_cpo_t / 0.217`). |

### 1.3 Spatial footprint, estimated yields, and native reference carbon stocks (columns 30–44)

| Column | Type | Unit | Definition |
|---|---|---|---|
| `descals2024_ind_ha`, `descals2024_smh_ha`, `descals2024_total_ha` | float | ha | The TreeMap (2026) 10 m mapped industrial, smallholder, and total closed-canopy oil palm area (`descals2024_*` names retained for schema continuity; populated for all 514 districts, including 25 non-producers with small mapped pixels). |
| `descals2024_peat_ha` | float | ha | The TreeMap (2026) oil palm area intersecting the GFW/MoA Indonesian peatland mask. |
| `peat_share` | float | fraction (0–1) | Drained organic soil fraction ($f_{\text{peat}}$): mapped ratio (`descals2024_peat_ha / descals2024_total_ha`) for `237` mapped producing districts (`101` positive, `136` mapped `0.0`); assumed `0.0` for `16` producing districts with `spatial_basis = centroid_fallback_zero_descals`; blank (`""`) for all `261` non-producing districts (`spatial_basis = non_producing`). |
| `yield_ffb_5yr_tm_tbm_t_ha` | float | t FFB/ha/yr | Estimated 5-year (2020–2024) area-weighted pooled FFB yield on `TM + TBM`. |
| `yield_ffb_5yr_tm_only_t_ha` | float | t FFB/ha/yr | Estimated 5-year FFB yield on mature `TM-only` area (FAOSTAT/Searchinger comparator). |
| `yield_ffb_5yr_all_planted_t_ha` | float | t FFB/ha/yr | Estimated 5-year FFB yield on full declared planted area (`TM + TBM + TR`). |
| `yield_cpo_5yr_tm_tbm_t_ha` | float | t CPO/ha/yr | Estimated 5-year CPO yield on `TM + TBM`. |
| `yield_ffb_3yr_2022_2024_tm_tbm_t_ha` | float | t FFB/ha/yr | Estimated 3-year (2022–2024) pooled FFB yield on `TM + TBM`. |
| `yield_ffb_2024_1yr_tm_tbm_t_ha` | float | t FFB/ha/yr | Estimated single-year 2024 ATAP FFB yield on `TM + TBM`. |
| `gcsc_mapspam_oilp_yield_t_ha` | float | t FFB/ha/yr | Optional WRI GCSC MapSPAM Admin 2 oil palm yield comparator (populated when `--gcsc-yield-csv` is passed; blank otherwise). |
| `frel_cnat_primary_tc_ha` | float | t C/ha | Peat-weighted MoEF (2022) Second FREL native primary forest carbon stock (AGB + BGB + DOM). |
| `ed3_cnat_biomass_dom_tc_ha` | float | t C/ha | Palm-pixel-weighted Searchinger (2018) `EDfig3` native vegetation carbon stock (Track A input). |
| `ed4_cnat_mineral_soil1m_tc_ha` | float | t C/ha | Mineral-palm-pixel-weighted Searchinger (2018) `EDfig4` top-1 m native soil carbon stock (Track A input). |

### 1.4 Per-hectare, per-tonne FFB, and headline product COC (columns 45–71)

| Column | Unit | Accounting track, pool, and basis |
|---|---|---|
| `coc_ha_trackB_25yr_biomass_dom_min_soc_tco2_ha_yr` | t $\text{CO}_2$/ha/yr | Track B (`AnP = 25 yr`) Pool 1 (`Biomass + DOM + mineral SOC`, empirical 20.8 t C/ha proxy on mineral share). |
| `coc_ha_trackB_25yr_biomass_dom_ipcc_soc0_tco2_ha_yr` | t $\text{CO}_2$/ha/yr | Track B (`AnP = 25 yr`) Pool 1 with zero mineral SOC loss assumption ($\Delta C_{\text{SOC,min}} = 0$). |
| `coc_ha_drained_organic_soil_ipcc_tco2_ha_yr` | t $\text{CO}_2$/ha/yr | Pool 2 (`Drained organic soil (peat)`), IPCC 2013 Wetlands (`43.34 × f_peat`, on-site CO₂ + off-site DOC). |
| `coc_ha_drained_organic_soil_sea_subsidence_tco2_ha_yr` | t $\text{CO}_2$/ha/yr | Pool 2 high-oxidation comparator, SEA subsidence compilation (`63.15 × f_peat`, applied without separate off-site DOC addition as a modelling assumption). |
| `coc_ha_trackB_25yr_primary_total_tco2_ha_yr` | t $\text{CO}_2\text{e}$/ha/yr | **Primary per-hectare total COC** (Pool 1 empirical SOC proxy + Pool 2 IPCC peat). |
| `coc_ha_trackB_25yr_sea_subsidence_peat_total_tco2_ha_yr` | t $\text{CO}_2\text{e}$/ha/yr | Track B `25 yr` total using SEA subsidence peat (`63.15`). |
| `coc_ha_trackB_25yr_ipcc_soc0_ipcc_peat_tco2_ha_yr` | t $\text{CO}_2\text{e}$/ha/yr | Track B `25 yr` total using zero mineral SOC loss + IPCC peat. |
| `coc_ha_trackA_4pct_biomass_dom_min_soc_tco2_ha_yr` | t $\text{CO}_2$/ha/yr | Track A (`4%` discounting, exact `MOESM2` Sheets 5 & 5c `t = 0..99`) Pool 1 (`EDfig3` + `-25%` mineral `EDfig4`). |
| `coc_ha_trackA_4pct_ipcc_peat_total_tco2_ha_yr` | t $\text{CO}_2\text{e}$/ha/yr | Track A `4%` total + IPCC peat. |
| `coc_ha_trackA_4pct_sea_subsidence_peat_total_tco2_ha_yr` | t $\text{CO}_2\text{e}$/ha/yr | Track A `4%` total + SEA subsidence peat. |
| `coc_ffb_trackB_25yr_biomass_dom_min_soc_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | Track B `25 yr` Pool 1 per tonne FFB (`TM + TBM` 5-yr yield). |
| `coc_ffb_drained_organic_soil_ipcc_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | Pool 2 IPCC peat per tonne FFB (`TM + TBM` 5-yr yield). |
| `coc_ffb_trackB_25yr_primary_total_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | **Primary FFB COC** (Track B `25 yr`, `TM + TBM`, 5-yr MA). |
| `coc_ffb_trackB_25yr_sea_subsidence_peat_total_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | FFB Track B `25 yr` with SEA subsidence peat. |
| `coc_ffb_trackB_25yr_ipcc_soc0_ipcc_peat_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | FFB Track B `25 yr` with zero mineral SOC loss. |
| `coc_ffb_trackB_25yr_primary_tm_only_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | FFB Track B `25 yr` on mature `TM-only` yield basis. |
| `coc_ffb_trackB_25yr_primary_all_planted_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | FFB Track B `25 yr` on `TM + TBM + TR` planted yield basis. |
| `coc_ffb_trackB_25yr_primary_3yr_ma_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | FFB Track B `25 yr` on 3-year (2022–2024) yield basis. |
| `coc_ffb_trackB_25yr_primary_2024_1yr_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | FFB Track B `25 yr` on 2024 single-year yield basis. |
| `coc_ffb_trackA_4pct_ipcc_peat_total_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | FFB Track A `4%` + IPCC peat (`TM + TBM` 5-yr yield). |
| `coc_ffb_trackA_4pct_sea_subsidence_peat_total_tco2e_t` | t $\text{CO}_2\text{e}$/t FFB | FFB Track A `4%` + SEA subsidence peat (`TM + TBM` 5-yr yield). |
| `coc_cpo_econ_trackB_25yr_primary_tco2e_t` | t $\text{CO}_2\text{e}$/t CPO | **Primary CPO COC** (Economic track, Track B `25 yr`). |
| `coc_cpo_econ_trackB_25yr_sea_subsidence_peat_tco2e_t` | t $\text{CO}_2\text{e}$/t CPO | CPO Economic track with SEA subsidence peat. |
| `coc_cpo_econ_trackA_4pct_ipcc_peat_tco2e_t` | t $\text{CO}_2\text{e}$/t CPO | CPO Economic track, Track A `4%` + IPCC peat. |
| `coc_fame_econ_trackB_25yr_primary_tco2e_t` | t $\text{CO}_2\text{e}$/t FAME | **Primary FAME mass COC** (Economic track, Track B `25 yr`). |
| `coc_fame_econ_trackB_25yr_primary_gco2e_mj` | g $\text{CO}_2\text{e}$/MJ | **Primary FAME energy COC** (Economic track, `LHV = 37.0 MJ/kg`). |
| `coc_fame_hybrid_trackB_25yr_primary_gco2e_mj` | g $\text{CO}_2\text{e}$/MJ | FAME energy COC under Hybrid allocation (Economic → Energy at Stage 3). |

---

## 2. `outputs/indonesia_kabupaten_514_coc_products_long.csv`

11,132 rows (`253` producing kabupatens × `4` allocation tracks × `11` products) × 28 columns. Primary key is `(kabupaten_geocode, allocation_track, product)`.

- **Key columns (1–13):** `province_geocode`, `kabupaten_geocode`, `province_name`, `kabupaten_name`, `island_frel`, `gid_1_gadm41`, `gid_2_gadm41`, `gadm_match_status`, `allocation_track` (`economic`, `hybrid`, `full_chain_energy`, `full_chain_mass`), `product` (`FFB`, `CPO`, `PKO`, `PKM`, `PKS`, `RBDPO`, `PFAD`, `RBDPKO`, `PKFAD`, `FAME`, `Crude_Glycerine`), `ffb_eq_multiplier` (t FFB-eq COC per t product), `yield_window_primary` (`2020-2024_5yr_MA`), and `yield_basis_primary` (`TM+TBM`).
- **Track B product COC columns (14–22, t $\text{CO}_2\text{e}$/t product):** `coc_trackB_25yr_biomass_dom_min_soc_tco2e_t` (Pool 1), `coc_trackB_25yr_drained_organic_soil_ipcc_tco2e_t` (Pool 2), `coc_trackB_25yr_primary_total_tco2e_t` (**primary total**), `coc_trackB_25yr_sea_subsidence_peat_total_tco2e_t`, `coc_trackB_25yr_ipcc_soc_ipcc_peat_tco2e_t`, `coc_trackB_20yr_ipcc_peat_tco2e_t` (`AnP = 20 yr`, Pool 2 invariant), `coc_trackB_30yr_ipcc_peat_tco2e_t` (`AnP = 30 yr`, Pool 2 invariant), `coc_trackB_25yr_primary_tm_only_tco2e_t`, and `coc_trackB_25yr_primary_2024_1yr_tco2e_t`.
- **Track A product COC columns (23–26, t $\text{CO}_2\text{e}$/t product):** `coc_trackA_4pct_ipcc_peat_tco2e_t`, `coc_trackA_4pct_sea_subsidence_peat_tco2e_t`, `coc_trackA_2pct_ipcc_peat_tco2e_t`, and `coc_trackA_6pct_ipcc_peat_tco2e_t`.
- **FAME energy-intensity columns (27–28, g $\text{CO}_2\text{e}$/MJ, populated for `product == "FAME"` only):** `fame_trackB_25yr_primary_gco2e_mj` and `fame_trackA_4pct_ipcc_peat_gco2e_mj`.

---

## 3. `outputs/indonesia_province_38_national_coc_summary.csv`

39 rows (`38` provinces plus `province_geocode = "00"`, `INDONESIA (TOTAL)`) × 48 columns. Every provincial and national figure aggregates bottom-up from the 514-kabupaten table:

- **Area, production, and yield (columns 1–18):** `province_geocode`, `province_name`, `island_frel`, `n_kabupatens`, `n_producing_kabupatens`, `total_tm_ha`, `total_tbm_ha`, `total_tr_ha`, `total_tm_tbm_ha` (all 514 districts), `producing_tm_tbm_ha` (253 producing districts used as per-ha and yield denominator), `total_planted_ha`, `total_cpo_t`, `total_ffb_t`, `descals2024_total_ha`, `descals2024_peat_ha`, `peat_share_tm_tbm_wtd` (`producing_tm_tbm_ha`-weighted peat share), `yield_ffb_5yr_tm_tbm_t_ha`, and `yield_ffb_5yr_tm_only_t_ha`.
- **Annual land-occupation `LU_COC` (columns 19–23, Mt $\text{CO}_2\text{e}$/yr):** `lu_coc_trackB_25yr_biomass_dom_min_soc_mtco2_yr`, `lu_coc_drained_organic_soil_ipcc_mtco2_yr`, `lu_coc_trackB_25yr_primary_total_mtco2_yr`, `lu_coc_trackB_25yr_sea_subsidence_peat_total_mtco2_yr`, and `lu_coc_trackA_4pct_ipcc_peat_total_mtco2_yr`.
- **Area-weighted per-hectare COC (columns 24–30, t $\text{CO}_2\text{e}$/ha/yr, divided by `producing_tm_tbm_ha`):** `coc_ha_trackB_25yr_biomass_dom_min_soc_tco2_ha_yr`, `coc_ha_drained_organic_soil_ipcc_tco2_ha_yr`, `coc_ha_trackB_25yr_primary_total_tco2_ha_yr`, `coc_ha_trackB_25yr_sea_subsidence_peat_total_tco2_ha_yr`, `coc_ha_trackB_25yr_ipcc_soc0_ipcc_peat_tco2_ha_yr`, `coc_ha_trackA_4pct_ipcc_peat_total_tco2_ha_yr`, and `coc_ha_trackA_4pct_sea_subsidence_peat_total_tco2_ha_yr`.
- **Production-weighted per-tonne FFB COC (columns 31–38, t $\text{CO}_2\text{e}$/t FFB):** `coc_ffb_trackB_25yr_biomass_dom_min_soc_tco2e_t`, `coc_ffb_drained_organic_soil_ipcc_tco2e_t`, `coc_ffb_trackB_25yr_primary_total_tco2e_t`, `coc_ffb_trackB_25yr_sea_subsidence_peat_total_tco2e_t`, `coc_ffb_trackB_25yr_ipcc_soc0_ipcc_peat_tco2e_t`, `coc_ffb_trackB_25yr_primary_tm_only_tco2e_t`, `coc_ffb_trackA_4pct_ipcc_peat_total_tco2e_t`, and `coc_ffb_trackA_4pct_sea_subsidence_peat_total_tco2e_t`.
- **Production-weighted CPO and FAME across allocation tracks (columns 39–48):** `coc_cpo_econ_tb25_primary_tco2e_t`, `coc_cpo_econ_tb25_sea_subsidence_peat_tco2e_t`, `coc_cpo_econ_tb25_primary_tm_only_tco2e_t`, `coc_cpo_econ_ta4_ipcc_tco2e_t`, `coc_cpo_energy_tb25_primary_tco2e_t`, `coc_cpo_mass_tb25_primary_tco2e_t`, `coc_fame_econ_tb25_primary_gco2e_mj`, `coc_fame_hybrid_tb25_primary_gco2e_mj`, `coc_fame_energy_tb25_primary_gco2e_mj`, and `coc_fame_mass_tb25_primary_gco2e_mj`.

---

## 4. `outputs/Indonesia_OilPalm_Regency_COC_v1.xlsx` (8 live-formula sheets)

| Sheet | Rows / structure | Formula architecture |
|---|---|---|
| `README_Metadata` | Method summary, color code, sheet map, bibliography | Text metadata (blue = input, black = same-sheet formula, green = cross-sheet link). |
| `Parameters_and_Allocation` | Sections A–D: core parameters, MoEF FREL lookup (`A20:C26`), stage mass/price/LHV shares (with single-source links `B30 = C15` OER and `D41 = C16` FAME LHV), 44 chained multipliers (`B47:E57`), Gate 1–3 conservation proof (`B58:E60`) | Live stage revenue, shares, PACT max/min ratios, chained multipliers, and conservation formulas. |
| `Summary_National_Provinces` | 38 provinces (`rows 4–41`) + `INDONESIA (NATIONAL TOTAL)` (`row 42`) × 33 columns | 100% live `SUMIFS` / `COUNTIFS` over `Kabupaten_514_Master` linked to `Parameters_and_Allocation`, restricting per-ha and yield denominators to `is_palm_producing = 1`. |
| `Kabupaten_514_Master` | 514 kabupatens (`rows 4–517`) + national total (`row 518`) × 61 columns (`A:BI`, with `BI` = `gadm_match_status`) | Full-precision statistical/spatial inputs in blue; live `INDEX/MATCH` MoEF FREL, per-ha, per-FFB, CPO, FAME, and `LU_COC` formulas. |
| `Products_National_4Tracks` | 44 rows (`4 tracks × 11 products`) × 13 columns | Live national production-weighted product factors across Track B (25/20/30 yr, SEA subsidence peat, TM-only), Track A 4%, FAME g/MJ, and Searchinger global benchmarks. |
| `Kabupaten_11Products_Econ` | 253 producing kabupatens (`rows 4–256`) × 17 columns | Live Economic-track COC for all 11 products + FAME g $\text{CO}_2\text{e}$/MJ per producing kabupaten. |
| `MultiYear_Yields_2016_2025` | Section A: 10-yr ATAP national panel + 4 moving averages; Section B: 2025 ATAP official FFB/CPO & implied OER by status | Live `AVERAGE` windows and implied OER (`=CPO/FFB`) verification against `0.217`. |
| `Checks` | 27 boolean verification assertions (`CHK-01`..`CHK-27`) + `MASTER GATE` (`row 31`) | Every check (including single-source OER and FAME LHV links) evaluates live across sheets and must return `TRUE`. |
