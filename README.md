# Indonesian regency-level oil palm carbon opportunity cost (COC)

Keeping land in oil palm production forgoes the carbon storage of native tropical forest and, where plantations sit on drained peat, sustains ongoing soil oxidation. Across Indonesia's **253 oil-palm-producing regencies and municipalities** during the 2020–2024 five-year baseline (`14.712 Mha` of mature and immature stands, `TM + TBM`), the primary annual land-occupation carbon opportunity cost (`LU_COC`) is **499.67 Mt $\text{CO}_2\text{e}$/yr**, or **33.96 t $\text{CO}_2\text{e}$/ha/yr**. Allocated by market value across commercial co-products, that land burden translates to **9.311 t $\text{CO}_2\text{e}$/t crude palm oil (CPO)** and **244.3 g $\text{CO}_2\text{e}$/MJ FAME biodiesel**.

This repository ships the subnational dataset, a live-formula Excel workbook, and a standalone Python build pipeline covering all **514 official Indonesian administrative districts (*kabupaten* / *kota*) across 38 provinces**. Only the **253 producing districts** carry product COC factors, spanning **11 palm-chain products** and **4 co-product allocation tracks** (`11,132` rows), while the **261 non-producing districts** remain blank in yield and COC fields. District estimates combine reconciled smallholder census statistics with industrial-estate output allocated from provincial totals; they estimate district-average land occupation rather than measured performance at an individual mill or estate.

The primary model (**Track B**) follows the GHG Protocol *Land Sector and Removals Guidance* Version 1.0 (LSRG v1.0, 2026) Chapter 8 linear annualization over `AnP = 25 years`, pairing official BPS/Ditjenbun statistics with MoEF Second FREL (2022) native forest stocks, 10 m oil palm mapping from The TreeMap (2026), Global Forest Watch peatland boundaries, and IPCC (2014) drained organic soil factors. A parallel benchmark (**Track A**) reproduces the Searchinger et al. (2018) `4%` discounting model (`MOESM2` Sheets 5 and 5c, `t = 0..99`) on the same district footprint.

---

## National headline results (2020–2024 5-year moving average, `TM + TBM`)

| Indicator (Indonesia national, Track B `AnP = 25 yr`, IPCC 2013 peat) | Biomass + DOM + mineral SOC (Pool 1) | Drained organic soil (peat) (Pool 2) | **Total COC** | Selected comparators |
|---|---:|---:|---:|---|
| **Annual land-occupation COC (`LU_COC`)** | 405.55 Mt/yr | 94.12 Mt/yr | **499.67 Mt $\text{CO}_2\text{e}$/yr** | Track A `4%` + IPCC peat: `450.84 Mt/yr`; SEA subsidence peat (no separate DOC): `542.69 Mt/yr` |
| **Per-hectare COC** *(253 producing districts: 14.712 Mha)* | 27.57 t/ha/yr | 6.40 t/ha/yr | **33.96 t $\text{CO}_2\text{e}$/ha/yr** | SEA subsidence peat: `36.89`; zero mineral SOC: `31.36`; Track A `4%`: `30.65` |
| **Fresh fruit bunches (`FFB`)** | 1.911 t/t | 0.444 t/t | **2.355 t $\text{CO}_2\text{e}$/t** | Searchinger (2018) global FFB: `2.174 t/t` |
| **Crude palm oil (`CPO`) — Economic (Primary, PACT v3.0)** | 7.557 t/t | 1.754 t/t | **9.311 t $\text{CO}_2\text{e}$/t** | SEA subsidence peat: `10.112`; `TM-only`: `7.945`; Track A `4%`: `8.401`; Searchinger global: `9.279` |
| **Crude palm oil (`CPO`) — Energy / Mass** | 7.262 / 6.610 | 1.685 / 1.534 | **8.947 / 8.144 t $\text{CO}_2\text{e}$/t** | Gate 1–3 land-COC conservation = `1.000000` on all 4 tracks |
| **`FAME` biodiesel — Economic / Hybrid / Energy / Mass** | — | — | **244.3 / 243.9 / 233.0 / 201.1 g $\text{CO}_2\text{e}$/MJ** | Track A `4%` Economic: `220.4 g/MJ`; Searchinger (2018) global: `250.0 g/MJ` |

Among Indonesia's **137 major producing districts** (`>= 10,000 ha TM + TBM`, `98.77%` of national CPO), Track B Economic CPO COC spans **`3.68` to `20.02 t CO₂e/t CPO`** (median `9.09`, 10th–90th percentile `6.27–15.77`). Two local variables explain most of that five-fold spread: mapped drained peat share (`0.0%` in districts such as Kuantan Singingi and Merauke to `89.8%` in Kubu Raya) and estimated 2020–2024 pooled FFB yield (`4.20 t/ha/yr` in Pohuwato to `23.51 t/ha/yr` in Merauke).

---

## Choosing a table for your use case

| What you know | File to open | Excel sheet | Notes |
|---|---|---|---|
| **Sourcing regency + palm product** (FFB, CPO, PKO, PKM, PKS, RBDPO, PFAD, RBDPKO, PKFAD, FAME, Crude Glycerine) | `outputs/indonesia_kabupaten_514_coc_products_long.csv` | `Kabupaten_11Products_Econ` *(economic track)* | Filter by 4-digit `kabupaten_geocode` (reliable join key across all 253 producing districts; `gid_2_gadm41` covers 244 of the 253 because 9 post-GADM-4.1 districts have no GADM ID), `allocation_track`, and `product`. |
| **Regency land area, yield, peat share, or Track A / sensitivity columns** | `outputs/indonesia_kabupaten_514_coc_master.csv` | `Kabupaten_514_Master` | Contains all 514 districts (`is_palm_producing = 1` for the 253 producing rows). Filter `spatial_basis == "descals2024_palm_pixels"` to exclude the 16 minor districts with assumed zero peat share. |
| **Province-level origin, national average, or fallback for marginal low-output districts** | `outputs/indonesia_province_38_national_coc_summary.csv` | `Summary_National_Provinces` | Publishes provincial and national factors for FFB, CPO, and FAME directly (for the other 8 products, multiply provincial FFB COC by the fixed allocation multipliers in `config/parameters.yaml` / `Parameters_and_Allocation`). Use the provincial factor when district output is too small for a stable yield estimate (for example, districts below `3.0 t FFB/ha/yr`; see `docs/METHODOLOGY.md §8`). |

These subnational factors estimate the **carbon opportunity cost of land occupation** for a known sourcing jurisdiction. For conditional **land carbon leakage** assessments under GHG Protocol Requirement 13, apply global default factors unless market traceability justifies a narrower replacement boundary (`docs/METHODOLOGY.md §1`).

---

## Repository structure

```text
indonesia-oilpalm-regency-coc/
├── README.md                                   # Overview, lookup guide, and reproduction commands
├── ACKNOWLEDGEMENTS.md                         # Data providers and standards acknowledgements
├── CHANGELOG.md                                # Semantic version history (v1.0.0)
├── CITATION.cff                                # Validated CFF 1.2.0 citation metadata
├── LICENSE                                     # MIT License (code)
├── LICENSE-DATA.md                             # CC BY-NC 4.0 (spatial outputs) / CC BY-SA 4.0 (Searchinger schedule) / CC BY 4.0 (docs & config)
├── pyproject.toml / requirements.txt           # Python >=3.11 dependencies
├── config/
│   └── parameters.yaml                         # External-source-linked parameter registry
├── data/
│   ├── README.md                               # Redistributed processed tables vs external raw GIS downloads
│   └── processed/                              # Processed 2016-2025 statistical, price, decay-schedule, and spatial tables
├── docs/
│   ├── METHODOLOGY.md                          # Technical methodology, equations, sensitivities, guidance, and bibliography
│   ├── DATA_DICTIONARY.md                      # Column-by-column schema for all CSVs and 8 workbook sheets
│   ├── SOURCES_AND_PROVENANCE.md               # Source catalog, table locators, DOIs, peat estimates, and BPS FOB trade comparison
│   └── VERIFICATION_AND_AUDIT.md               # Reconciliation residuals, conservation checks, and workbook audit receipt
├── outputs/
│   ├── Indonesia_OilPalm_Regency_COC_v1.xlsx   # 8-sheet live-formula workbook (24,177 formulas, 27/27 Checks TRUE)
│   ├── indonesia_kabupaten_514_coc_master.csv  # 514 kabupatens x 71 columns (areas, yields, peat, Track B & Track A COC)
│   ├── indonesia_kabupaten_514_coc_products_long.csv  # 11,132 rows x 28 cols (253 kabs x 4 tracks x 11 products)
│   ├── indonesia_province_38_national_coc_summary.csv # 38 provinces + Indonesia national summary (48 cols)
│   ├── national_coc_reconciliation_audit.json  # Machine-readable reconciliation and allocation audit
│   └── MANIFEST_SHA256.json                    # SHA-256 checksums and byte sizes for all deliverables
└── scripts/
    ├── build_national_514_coc.py               # Standalone pipeline rebuilding all CSV outputs & audit JSON
    ├── build_coc_workbook.py                   # Builds & LibreOffice-recalculates the 8-sheet live-formula workbook
    ├── extract_national_514_spatial.py         # 10 m The TreeMap (2026) x GFW peat x Searchinger EDfig3/EDfig4 spatial overlay
    └── verify_release.py                       # Integrity, direct conservation, full parity, leak-scan & manifest verifier
```

---

## Verify shipped files or reproduce locally

Running the verification or rebuild scripts requires **Python 3.11+** (`pyyaml`, `openpyxl`) and **LibreOffice (`soffice`)** for headless spreadsheet recalculation.

### 1. Verify the distributed release files (before rebuilding)

```bash
# Using uv (recommended)
uv run python scripts/verify_release.py --verify-manifest

# Or with standard pip / venv
pip install -r requirements.txt
python scripts/verify_release.py --verify-manifest
```

### 2. Rebuild all outputs locally from processed inputs

```bash
# Using uv
uv run python scripts/build_national_514_coc.py
uv run python scripts/build_coc_workbook.py
uv run python scripts/verify_release.py

# Or with standard pip / venv
python scripts/build_national_514_coc.py
python scripts/build_coc_workbook.py
python scripts/verify_release.py
```

Rebuilt CSV and JSON outputs match the shipped files byte for byte. Rebuilding `outputs/Indonesia_OilPalm_Regency_COC_v1.xlsx` via LibreOffice updates creation and modification timestamps inside `docProps/core.xml`, so the rebuilt `.xlsx` ZIP hash differs from the shipped `outputs/MANIFEST_SHA256.json` even though all worksheet values and formulas match (`scripts/verify_release.py` verifies all numerical, conservation, formula, and parity checks directly). Run `verify_release.py --write-manifest` only when cutting a new release artifact; a freshly written manifest records your local build rather than confirming the original distributed bytes.

Optional flags:

- Pass `--gcsc-yield-csv /path/to/yield_factor_gadm2.csv` to `scripts/build_national_514_coc.py` to populate the `gcsc_mapspam_oilp_yield_t_ha` cross-check column from WRI's [GCSC repository](https://github.com/wri/GCSC).
- Pass `--self-test` to `scripts/verify_release.py` to exercise negative probes covering text leaks, XLSX metadata XML leaks, corrupted product-factor cells, and tampered manifest hashes.
- To rebuild `data/processed/national_514_spatial_overlay.csv` from raw third-party GIS rasters and vectors, install the optional `[spatial]` dependencies (`geopandas`, `numpy`, `gdal`) and follow `data/README.md`.

---

## Documentation

- **[Methodology (`docs/METHODOLOGY.md`)](docs/METHODOLOGY.md):** Accounting scope, carbon pools and equations, spatial and statistical derivation, 4-track co-product allocation, sensitivity crosswalk, limitations, application guidance, and bibliography.
- **[Data dictionary (`docs/DATA_DICTIONARY.md`)](docs/DATA_DICTIONARY.md):** Column definitions, units, denominators, missing-value and zero rules, and join keys (`BPS/BIG` 4-digit primary key and 1:1 `GADM 4.1` crosswalk with `gadm_match_status`).
- **[Sources and provenance (`docs/SOURCES_AND_PROVENANCE.md`)](docs/SOURCES_AND_PROVENANCE.md):** Publication editions, available table locators, spatial DOIs and schema requirements, 14-estimate peatland subsidence table, and 8-digit BPS FOB versus 6-digit UN Comtrade trade comparison.
- **[Verification and audit (`docs/VERIFICATION_AND_AUDIT.md`)](docs/VERIFICATION_AND_AUDIT.md):** Statistical reconciliation checks, direct Gate 1–3 conservation (`1.000000`), 2025 ATAP OER cross-check (`0.21482`), full 3,036-cell CSV-to-XLSX parity (`2,783` district-by-product plus `253` FAME energy-intensity cells), 3-probe dynamic perturbation results, and scanner scope.

---

## Citation and licensing

- **Citation:** Use GitHub's *"Cite this repository"* button or `CITATION.cff` (`Prawiranegara, I., 2026`, v1.0.0).
- **Code license:** MIT License (`LICENSE`).
- **Data and documentation license:** Spatial-derived tables and workbook (`data/processed/national_514_spatial_overlay.csv` and `outputs/*`) are licensed under **CC BY-NC 4.0** to align with upstream The TreeMap (2026) (`10.5281/zenodo.20747717`); the extracted Searchinger et al. (2018) decay schedule (`data/processed/searchinger_2018_moesm2_5c_decay_schedule.csv`) is redistributed under **CC BY-SA 4.0**; original documentation, parameters, and non-spatial compilations are licensed under **CC BY 4.0** (see `LICENSE-DATA.md`).
