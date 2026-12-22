# Data and documentation license

## Spatial-derived dataset outputs (`CC BY-NC 4.0`)

Because the 10 m oil palm spatial overlay (`data/processed/national_514_spatial_overlay.csv`), industrial-estate district disaggregation weights, peatland overlap fractions, and derived COC tables and workbook in `outputs/` incorporate derivatives of **The TreeMap (2026) Global oil palm expansion 2001–2024 (v1.1)** (`https://doi.org/10.5281/zenodo.20747717`, licensed under **CC BY-NC 4.0**), all derived spatial overlays and output dataset deliverables (`data/processed/national_514_spatial_overlay.csv` and `outputs/*`) are distributed under the **Creative Commons Attribution-NonCommercial 4.0 International License (CC BY-NC 4.0)**. Column names prefixed `descals2024_*` are retained for schema continuity with earlier global oil palm mapping releases.

To view a copy of this license, visit <https://creativecommons.org/licenses/by-nc/4.0/>.

Commercial use of these spatial-derived tables or workbook outputs requires separate permission from the upstream rights holders (The TreeMap, 2026) or rebuilding the spatial overlay against an alternative commercial-use oil palm map via `scripts/extract_national_514_spatial.py`.

## Redistributed Searchinger et al. (2018) decay schedule (`CC BY-SA 4.0`)

The file `data/processed/searchinger_2018_moesm2_5c_decay_schedule.csv` reproduces verbatim two 100-year release-fraction rows (`B15:CW15`, tropical moist forest biomass release; `B23:CW23`, soil carbon release) from Sheet `5c` of the supplementary workbook `41586_2018_757_MOESM2_ESM.xlsx` accompanying Searchinger et al. (2018), *Nature* 564:249–253 (<https://doi.org/10.1038/s41586-018-0757-z>). Per that workbook's *Copyright and license* sheet, copyright is held by **Timothy D. Searchinger, Stefan Wirsenius, Tim Beringer, and Patrice Dumas**, and the workbook is licensed under the **Creative Commons Attribution-ShareAlike 4.0 International License (CC BY-SA 4.0)** (<https://creativecommons.org/licenses/by-sa/4.0/>). This extracted schedule CSV is redistributed under **CC BY-SA 4.0** with that attribution intact, separate from the original `CC BY 4.0` compilations below.

## Original documentation, parameters, and non-spatial compilations (`CC BY 4.0`)

Original technical documentation in `docs/`, repository metadata (`README.md`, `ACKNOWLEDGEMENTS.md`, `CHANGELOG.md`), the parameter configuration (`config/parameters.yaml`), and original non-spatial official statistical and trade compilations in `data/processed/` (excluding `national_514_spatial_overlay.csv` and `searchinger_2018_moesm2_5c_decay_schedule.csv`) are licensed under the **Creative Commons Attribution 4.0 International License (CC BY 4.0)** (<https://creativecommons.org/licenses/by/4.0/>).

## Software code (`MIT`)

All Python scripts under `scripts/` are licensed under the **MIT License** (see `LICENSE`).

## Third-party source data

Underlying third-party statistical, spatial, and scientific source datasets are **not** relicensed by this repository and remain subject to the terms and licenses of their original publishers:

- **BPS-Statistics Indonesia (Badan Pusat Statistik)** and **Directorate General of Estate Crops (Direktorat Jenderal Perkebunan, Ministry of Agriculture, Republic of Indonesia)** — official Indonesian agricultural and trade statistics (cited in `docs/SOURCES_AND_PROVENANCE.md`).
- **Ministry of Environment and Forestry (MoEF), Republic of Indonesia** — Second Forest Reference Emission Level (FREL) 2022 carbon stocks.
- **The TreeMap (2026)** — *Global oil palm expansion 2001–2024 (v1.1)*, licensed under **CC BY-NC 4.0** via Zenodo (<https://doi.org/10.5281/zenodo.20747717>).
- **Global Forest Watch / Ministry of Agriculture (MoA)** — Indonesian peatland extent polygon layer (<https://data.globalforestwatch.org/datasets/gfw::indonesia-peat-lands/>).
- **Trase / BPS / BIG** — 2024 38-province / 514-kabupaten Indonesian administrative boundary polygons (`EPSG:4326`) and **GADM 4.1** administrative identifiers (<https://gadm.org/>).
- **Searchinger, T. D., Wirsenius, S., Beringer, T., and Dumas, P. (2018)** — Global native vegetation (`EDfig3`) and soil (`EDfig4`) carbon rasters and Carbon Benefits Index workbook (`MOESM2`, **CC BY-SA 4.0**), *Nature* 564:249–253 (<https://doi.org/10.1038/s41586-018-0757-z>).
- **World Resources Institute (WRI) Global Crop-Specific Carbon (GCSC) database** — optional MapSPAM Admin 2 yield comparator (<https://github.com/wri/GCSC>); not redistributed in this repository.
