#!/usr/bin/env python3
"""National 514-kabupaten 10 m spatial overlay for Indonesian oil palm COC accounting.

Scans all 207 The TreeMap (2026) Global_OPExpansion_2001-2024 (v1.1, 10 m,
Zenodo DOI 10.5281/zenodo.20747717, CC BY-NC 4.0) GeoTIFF tiles intersecting
Indonesia's 514 official BPS/BIG kabupatens/kotas (38 provinces), intersected with:
  - Global Forest Watch / Ministry of Agriculture Indonesian peatland mask (1,524 polygons)
  - Searchinger et al. (2018) EDfig3 (0.5 deg native vegetation carbon, t C/ha)
  - Searchinger et al. (2018) EDfig4 (0.5 deg native top-1 m soil carbon, t C/ha)

Pixel encoding in The TreeMap (2026) v1.1 follows ABFFYY:
  - A = pixel // 100000 (1 = industrial estate, 2 = smallholder)
  - YY = pixel % 100 (15 pools plantings established through 2015; 16..24 = 2016..2024)

Required GeoJSON attributes:
  - --kab-geojson: 514 features (EPSG:4326) with province_geocode, kabupaten_geocode,
    province_name, kabupaten_name, and polygon geometry.
  - --peat-geojson: Indonesian peatland polygons (EPSG:4326; geometry only).

Writes reusable static spatial cache:
  data/processed/national_514_spatial_overlay.csv

Usage:
  python scripts/extract_national_514_spatial.py \\
    --descals-dir data/raw/Descals_OPExpansion_2001-2024 \\
    --kab-geojson data/raw/kabupaten_514.geojson \\
    --peat-geojson data/raw/gfw_indonesia_peat_lands.geojson \\
    --edfig3-zip data/raw/41586_2018_757_MOESM3_ESM.zip \\
    --edfig4-zip data/raw/41586_2018_757_MOESM4_ESM.zip
"""
from __future__ import annotations

import argparse
import csv
import math
import tempfile
import time
import zipfile
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path
from typing import Any

import geopandas as gpd
import numpy as np
from osgeo import gdal, ogr

gdal.UseExceptions()

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_OUT_CSV = ROOT / "data" / "processed" / "national_514_spatial_overlay.csv"

_ED3: np.ndarray | None = None
_ED3_HDR: dict[str, float] | None = None
_ED4: np.ndarray | None = None
_ED4_HDR: dict[str, float] | None = None


def load_asc_from_zip(zip_path: Path) -> tuple[np.ndarray, dict[str, float]]:
    with zipfile.ZipFile(zip_path) as zf:
        asc_name = [n for n in zf.namelist() if n.lower().endswith(".asc")][0]
        lines = zf.read(asc_name).decode("utf-8").splitlines()
    hdr: dict[str, float] = {}
    for line in lines[:6]:
        k, v = line.split()
        hdr[k.lower()] = float(v)
    nrows, ncols = int(hdr["nrows"]), int(hdr["ncols"])
    arr = np.loadtxt(lines[6 : 6 + nrows], dtype=np.float64)
    assert arr.shape == (nrows, ncols), f"Unexpected ASC shape {arr.shape}"
    return arr, hdr


def _init_worker(ed3_zip: str, ed4_zip: str) -> None:
    global _ED3, _ED3_HDR, _ED4, _ED4_HDR
    _ED3, _ED3_HDR = load_asc_from_zip(Path(ed3_zip))
    _ED4, _ED4_HDR = load_asc_from_zip(Path(ed4_zip))


def _process_tile(args: tuple[str, str, str, int]) -> np.ndarray:
    """Process one 10 m Descals tile across all 514 kabupatens in 1,000-row strips."""
    tif_path, kab_gpkg, peat_gpkg, n_kab = args
    assert _ED3 is not None and _ED3_HDR is not None
    assert _ED4 is not None and _ED4_HDR is not None
    ed3, ed3_hdr = _ED3, _ED3_HDR
    ed4, ed4_hdr = _ED4, _ED4_HDR
    nd3, nd4 = ed3_hdr["nodata_value"], ed4_hdr["nodata_value"]

    ds = gdal.Open(tif_path)
    gt = ds.GetGeoTransform()
    nx, ny = ds.RasterXSize, ds.RasterYSize

    xmin = gt[0]
    xmax = gt[0] + nx * gt[1]
    ymax = gt[3]
    ymin = gt[3] + ny * gt[5]
    if ymin > ymax:
        ymin, ymax = ymax, ymin

    kab_mem = gdal.GetDriverByName("MEM").Create("", nx, ny, 1, gdal.GDT_UInt16)
    kab_mem.SetGeoTransform(gt)
    kab_mem.SetProjection(ds.GetProjection())
    kvec = ogr.Open(kab_gpkg)
    klyr = kvec.GetLayer(0)
    klyr.SetSpatialFilterRect(xmin, ymin, xmax, ymax)
    if klyr.GetFeatureCount() == 0:
        return np.zeros((n_kab + 1, 11), dtype=np.float64)
    gdal.RasterizeLayer(kab_mem, [1], klyr, options=["ATTRIBUTE=kid"])

    pvec = ogr.Open(peat_gpkg)
    plyr = pvec.GetLayer(0)
    plyr.SetSpatialFilterRect(xmin, ymin, xmax, ymax)
    has_peat = plyr.GetFeatureCount() > 0
    g_band = None
    if has_peat:
        peat_mem = gdal.GetDriverByName("MEM").Create("", nx, ny, 1, gdal.GDT_Byte)
        peat_mem.SetGeoTransform(gt)
        peat_mem.SetProjection(ds.GetProjection())
        gdal.RasterizeLayer(peat_mem, [1], plyr, burn_values=[1])
        g_band = peat_mem.GetRasterBand(1)

    band = ds.GetRasterBand(1)
    k_band = kab_mem.GetRasterBand(1)

    # Columns per kabupaten:
    # 0: ind_ha, 1: smh_ha, 2: ind_peat_ha, 3: smh_peat_ha, 4: young_2021_2024_ha,
    # 5: ed3_sum, 6: ed3_ha, 7: ed4_min_sum, 8: ed4_min_ha, 9: ed4_all_sum, 10: ed4_all_ha
    kab_stats = np.zeros((n_kab + 1, 11), dtype=np.float64)

    step = 1000
    for y0 in range(0, ny, step):
        n = min(step, ny - y0)
        v = band.ReadAsArray(0, y0, nx, n)
        if not v.any():
            continue
        kid = k_band.ReadAsArray(0, y0, nx, n)
        m_kab = (v > 0) & (kid > 0)
        if not m_kab.any():
            continue

        lat = gt[3] + gt[5] * (y0 + np.arange(n) + 0.5)
        row_ha = (abs(gt[1]) * 111320.0 * np.cos(np.radians(lat))) * (abs(gt[5]) * 110574.0) / 1e4
        ha = np.broadcast_to(row_ha[:, None], v.shape)

        ys, xs = np.nonzero(m_kab)
        kv = kid[ys, xs]
        vv = v[ys, xs]
        hv = ha[ys, xs]

        if g_band is not None:
            peat = g_band.ReadAsArray(0, y0, nx, n)
            pv = peat[ys, xs] > 0
        else:
            pv = np.zeros(kv.shape, dtype=bool)

        aa = vv // 100000
        yy = vv % 100

        np.add.at(kab_stats[:, 0], kv[aa == 1], hv[aa == 1])
        np.add.at(kab_stats[:, 1], kv[aa == 2], hv[aa == 2])
        if pv.any():
            np.add.at(kab_stats[:, 2], kv[(aa == 1) & pv], hv[(aa == 1) & pv])
            np.add.at(kab_stats[:, 3], kv[(aa == 2) & pv], hv[(aa == 2) & pv])
        np.add.at(kab_stats[:, 4], kv[yy >= 21], hv[yy >= 21])

        lon_px = gt[0] + gt[1] * (xs + 0.5)
        lat_px = gt[3] + gt[5] * (y0 + ys + 0.5)

        c3 = np.clip(((lon_px - ed3_hdr["xllcorner"]) / ed3_hdr["cellsize"]).astype(int), 0, ed3.shape[1] - 1)
        r3 = np.clip((ed3.shape[0] - 1 - ((lat_px - ed3_hdr["yllcorner"]) / ed3_hdr["cellsize"]).astype(int)), 0, ed3.shape[0] - 1)
        val3 = ed3[r3, c3]
        ok3 = (val3 != nd3) & (val3 > 0)
        np.add.at(kab_stats[:, 5], kv[ok3], val3[ok3] * hv[ok3])
        np.add.at(kab_stats[:, 6], kv[ok3], hv[ok3])

        c4 = np.clip(((lon_px - ed4_hdr["xllcorner"]) / ed4_hdr["cellsize"]).astype(int), 0, ed4.shape[1] - 1)
        r4 = np.clip((ed4.shape[0] - 1 - ((lat_px - ed4_hdr["yllcorner"]) / ed4_hdr["cellsize"]).astype(int)), 0, ed4.shape[0] - 1)
        val4 = ed4[r4, c4]
        ok4_all = (val4 != nd4) & (val4 > 0)
        ok4_min = ok4_all & (~pv)
        if ok4_min.any():
            np.add.at(kab_stats[:, 7], kv[ok4_min], val4[ok4_min] * hv[ok4_min])
            np.add.at(kab_stats[:, 8], kv[ok4_min], hv[ok4_min])
        np.add.at(kab_stats[:, 9], kv[ok4_all], val4[ok4_all] * hv[ok4_all])
        np.add.at(kab_stats[:, 10], kv[ok4_all], hv[ok4_all])

    return kab_stats


def parse_args() -> argparse.Namespace:
    ap = argparse.ArgumentParser(description="Extract 10 m The TreeMap (2026) x GFW peat x Searchinger EDfig3/EDfig4 spatial overlay.")
    ap.add_argument("--descals-dir", type=Path, required=True, help="Directory containing The TreeMap (2026) v1.1 grid/ and tiles/")
    ap.add_argument("--kab-geojson", type=Path, required=True, help="514-kabupaten GeoJSON (BPS/BIG 38-province standard)")
    ap.add_argument("--peat-geojson", type=Path, required=True, help="GFW / Ministry of Agriculture Indonesian peatland GeoJSON")
    ap.add_argument("--edfig3-zip", type=Path, required=True, help="Searchinger et al. (2018) MOESM3 EDfig3 ASCII zip")
    ap.add_argument("--edfig4-zip", type=Path, required=True, help="Searchinger et al. (2018) MOESM4 EDfig4 ASCII zip")
    ap.add_argument("--out-csv", type=Path, default=DEFAULT_OUT_CSV, help="Output CSV path")
    ap.add_argument("--workers", type=int, default=8, help="Parallel tile workers (default: 8)")
    return ap.parse_args()


def main() -> None:
    args = parse_args()
    t0 = time.monotonic()
    args.out_csv.parent.mkdir(parents=True, exist_ok=True)

    kab = gpd.read_file(args.kab_geojson).to_crs(4326)
    kab = kab.sort_values(["province_geocode", "kabupaten_geocode"]).reset_index(drop=True)
    n_kab = len(kab)
    assert n_kab == 514, f"Expected 514 kabupatens, got {n_kab}"
    kab["kid"] = np.arange(1, n_kab + 1, dtype=np.int32)

    ed3, ed3_hdr = load_asc_from_zip(args.edfig3_zip)
    ed4, ed4_hdr = load_asc_from_zip(args.edfig4_zip)
    nd3, nd4 = ed3_hdr["nodata_value"], ed4_hdr["nodata_value"]
    cent_pts = kab.geometry.representative_point()

    with tempfile.TemporaryDirectory(prefix="idn_coc_spatial_") as tmp_str:
        work_tmp = Path(tmp_str)
        kab_gpkg = work_tmp / "kab_514.gpkg"
        peat_gpkg = work_tmp / "peat_idn.gpkg"
        kab[["kid", "kabupaten_geocode", "geometry"]].to_file(kab_gpkg, driver="GPKG")

        peat = gpd.read_file(args.peat_geojson).to_crs(4326)
        peat[["geometry"]].to_file(peat_gpkg, driver="GPKG")

        grid = gpd.read_file(args.descals_dir / "grid" / "Grid_OPExpansion_2001-2024.shp").to_crs(4326)
        hit = gpd.sjoin(grid, kab[["kid", "geometry"]], predicate="intersects")
        tile_ids = sorted({int(i) for i in hit["ID"]})
        tifs = [args.descals_dir / "tiles" / f"Global_OPExpansion_2001-2024_ID-{i}.tif" for i in tile_ids]
        tifs = [t for t in tifs if t.exists()]
        print(f"Scanning {len(tifs)} Descals 2024 10 m tiles across {n_kab} kabupatens ({args.workers} workers) ...")

        tot = np.zeros((n_kab + 1, 11), dtype=np.float64)
        jobs = [(str(t), str(kab_gpkg), str(peat_gpkg), n_kab) for t in tifs]
        with ProcessPoolExecutor(
            max_workers=args.workers,
            initializer=_init_worker,
            initargs=(str(args.edfig3_zip), str(args.edfig4_zip)),
        ) as ex:
            for idx, res in enumerate(ex.map(_process_tile, jobs), start=1):
                tot += res
                if idx % 50 == 0 or idx == len(tifs):
                    print(f"  completed {idx}/{len(tifs)} tiles ({time.monotonic() - t0:.1f}s)")

    prov_ind_totals: dict[str, float] = {}
    prov_tot_totals: dict[str, float] = {}
    for idx, row in kab.iterrows():
        kid = idx + 1
        pg = str(row["province_geocode"])
        prov_ind_totals[pg] = prov_ind_totals.get(pg, 0.0) + tot[kid, 0]
        prov_tot_totals[pg] = prov_tot_totals.get(pg, 0.0) + tot[kid, 0] + tot[kid, 1]

    out_rows: list[dict[str, Any]] = []
    for idx, row in kab.iterrows():
        kid = idx + 1
        st = tot[kid]
        d_ind, d_smh = float(st[0]), float(st[1])
        d_tot = d_ind + d_smh
        d_ind_peat, d_smh_peat = float(st[2]), float(st[3])
        d_peat = d_ind_peat + d_smh_peat
        d_young = float(st[4])

        peat_share = d_peat / d_tot if d_tot > 0 else math.nan
        young_share = d_young / d_tot if d_tot > 0 else math.nan

        ed3_val = st[5] / st[6] if st[6] > 0 else math.nan
        ed4_min = st[7] / st[8] if st[8] > 0 else math.nan
        ed4_all = st[9] / st[10] if st[10] > 0 else math.nan
        ed4_basis = "palm_mineral_pixels" if st[8] > 0 else ("palm_all_pixels_fallback" if st[10] > 0 else "none")
        ed4_used = ed4_min if st[8] > 0 else ed4_all

        pt = cent_pts.iloc[idx]
        if pt is not None and not pt.is_empty:
            c3 = int(np.clip((pt.x - ed3_hdr["xllcorner"]) / ed3_hdr["cellsize"], 0, ed3.shape[1] - 1))
            r3 = int(np.clip(ed3.shape[0] - 1 - int((pt.y - ed3_hdr["yllcorner"]) / ed3_hdr["cellsize"]), 0, ed3.shape[0] - 1))
            cent_ed3 = float(ed3[r3, c3]) if (ed3[r3, c3] != nd3 and ed3[r3, c3] > 0) else math.nan
            c4 = int(np.clip((pt.x - ed4_hdr["xllcorner"]) / ed4_hdr["cellsize"], 0, ed4.shape[1] - 1))
            r4 = int(np.clip(ed4.shape[0] - 1 - int((pt.y - ed4_hdr["yllcorner"]) / ed4_hdr["cellsize"]), 0, ed4.shape[0] - 1))
            cent_ed4 = float(ed4[r4, c4]) if (ed4[r4, c4] != nd4 and ed4[r4, c4] > 0) else math.nan
        else:
            cent_ed3 = math.nan
            cent_ed4 = math.nan

        pg = str(row["province_geocode"])
        w_ind = d_ind / prov_ind_totals[pg] if prov_ind_totals[pg] > 0 else 0.0
        w_tot = d_tot / prov_tot_totals[pg] if prov_tot_totals[pg] > 0 else 0.0

        def fopt(val: float, digits: int) -> str:
            return "" if math.isnan(val) else f"{val:.{digits}f}"

        out_rows.append({
            "province_geocode": pg,
            "kabupaten_geocode": str(row["kabupaten_geocode"]),
            "province_name": row["province_name"],
            "kabupaten_name": row["kabupaten_name"],
            "descals2024_ind_ha": round(d_ind, 2),
            "descals2024_smh_ha": round(d_smh, 2),
            "descals2024_total_ha": round(d_tot, 2),
            "descals2024_ind_peat_ha": round(d_ind_peat, 2),
            "descals2024_smh_peat_ha": round(d_smh_peat, 2),
            "descals2024_peat_ha": round(d_peat, 2),
            "descals2024_young_2021_2024_ha": round(d_young, 2),
            "peat_share": fopt(peat_share, 6),
            "young_2021_2024_share": fopt(young_share, 6),
            "prov_ind_alloc_weight": round(w_ind, 8),
            "prov_total_palm_weight": round(w_tot, 8),
            "ed3_cnat_veg_tc_ha": fopt(ed3_val, 3),
            "ed3_covered_ha": round(float(st[6]), 2),
            "ed4_cnat_soil1m_tc_ha": fopt(ed4_used, 3),
            "ed4_basis": ed4_basis,
            "ed4_mineral_covered_ha": round(float(st[8]), 2),
            "centroid_ed3_tc_ha": fopt(cent_ed3, 3),
            "centroid_ed4_tc_ha": fopt(cent_ed4, 3),
        })

    with open(args.out_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(out_rows[0].keys()), lineterminator="\n")
        w.writeheader()
        w.writerows(out_rows)

    tot_ind = sum(r["descals2024_ind_ha"] for r in out_rows)
    tot_smh = sum(r["descals2024_smh_ha"] for r in out_rows)
    tot_all = tot_ind + tot_smh
    tot_peat = sum(r["descals2024_peat_ha"] for r in out_rows)
    n_pos = sum(1 for r in out_rows if r["descals2024_total_ha"] > 0)
    print(f"Wrote {args.out_csv} ({len(out_rows)} kabupatens, {n_pos} with Descals 2024 palm) in {time.monotonic() - t0:.1f}s")
    print(f"National Descals 2024 totals: Industrial={tot_ind:,.0f} ha | Smallholder={tot_smh:,.0f} ha | Total={tot_all:,.0f} ha | On-peat={tot_peat:,.0f} ha ({100*tot_peat/tot_all:.2f}%)")


if __name__ == "__main__":
    main()
