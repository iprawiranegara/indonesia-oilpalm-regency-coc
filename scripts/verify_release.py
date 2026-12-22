#!/usr/bin/env python3
"""External-release verification gate and SHA-256 manifest builder.

Runs comprehensive technical and publication-hygiene checks across the repository:
  1. Deliverable integrity:
       - Exact row counts (514 master, 253 producing, 11,132 long, 39 summary).
       - GADM 4.1 crosswalk uniqueness (zero duplicated non-blank gid_2_gadm41) and
         non-producing peat_share blank hygiene.
       - Long-table key uniqueness on (kabupaten_geocode, allocation_track, product)
         and direct Gate 1-3 conservation recomputation from long_rows for all 1,012
         district x allocation-track combinations.
       - Full 253 x 11 = 2,783 district x product parity plus 253 FAME g/MJ cells
         between long_rows and XLSX Kabupaten_11Products_Econ, plus national summary
         parity (Track B and Track A).
       - 0 Excel error cells, 0 missing formula caches, 27/27 Checks + Master Gate TRUE.
  2. Workbook hygiene: zero comments, zero hidden sheets, zero external links, zero
     customXml/webextensions, zero embedded local folder paths (absPath), and leak scan
     over workbook metadata/sharedStrings/rels XML members.
  3. External-release leak scan: checks every tracked text file (Markdown, Python, YAML,
     JSON, CSV, CFF, TXT, TOML, LOCK) except this script itself, plus every XLSX cell
     and non-worksheet XML part.
  4. Manifest integrity: verifies existing outputs/MANIFEST_SHA256.json SHA-256 hashes
     (default when present, or explicitly via --verify-manifest), or regenerates the
     manifest via --write-manifest.
  5. Optional --self-test: runs negative probes for text leaks, XLSX metadata leaks,
     a single corrupted district-product CSV cell, and a tampered manifest hash.

Usage:
  python scripts/verify_release.py [--write-manifest] [--verify-manifest] [--self-test]
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any

import openpyxl
import yaml

ROOT = Path(__file__).resolve().parents[1]

# Keep site-specific names outside the release. Use --private-terms to add
# one literal identifier per line from a local file.
LEAK_RULES: list[tuple[str, re.Pattern[str]]] = [
    ("local_unix_path", re.compile(r"(?<![\w:/])/(?:data|home|mnt|Users|Volumes|root)/")),
    ("local_windows_path", re.compile(r"(?<!\w)[A-Za-z]:[\\/](?!/)")),
    ("internal_workstream", re.compile(r"\b[A-Z]_\d+_[A-Z][\w-]*|\bAGENTS\.md\b")),
    ("internal_decision_id", re.compile(r"\b(?:DEC-\d+|[A-Z]-\d{2,}|[A-Z]\d+-\d{2,})\b")),
    ("internal_tool_author", re.compile(r"\b(?:generated|prepared) by (?:the )?internal\b", re.I)),
    ("host_or_user_token", re.compile(r"\b(?:build-host|local-user|workstation)-[\w-]+\b", re.I)),
    ("unresolved_placeholder", re.compile(r"\b(?:TODO|WIP|SOURCE NEEDED|TBD)\b")),
]

TEXT_EXTS = {".md", ".py", ".yaml", ".yml", ".json", ".csv", ".cff", ".txt", ".toml", ".lock"}
TEXT_NAMES = {"LICENSE", ".gitignore"}


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def scan_text(rel_label: str, text: str) -> list[dict[str, Any]]:
    hits: list[dict[str, Any]] = []
    for lineno, line in enumerate(text.splitlines(), start=1):
        for rule_name, pat in LEAK_RULES:
            for m in pat.finditer(line):
                hits.append({
                    "file": rel_label,
                    "line": lineno,
                    "rule": rule_name,
                    "match": m.group(0),
                    "context": line.strip()[:160],
                })
    return hits


def scan_repository(repo_root: Path) -> tuple[list[dict[str, Any]], dict[str, int]]:
    hits: list[dict[str, Any]] = []
    scanned_text = 0
    scanned_xlsx = 0
    scanned_xlsx_xml = 0
    for p in sorted(repo_root.rglob("*")):
        if not p.is_file():
            continue
        rel = p.relative_to(repo_root)
        if ".git" in rel.parts or "__pycache__" in rel.parts or ".venv" in rel.parts or "venv" in rel.parts:
            continue
        if rel.as_posix() == "scripts/verify_release.py":
            # The built-in examples deliberately trigger the generic rules.
            # Private identifiers must not appear even in this file.
            hits.extend(h for h in scan_text(rel.as_posix(), p.read_text(encoding="utf-8"))
                        if h["rule"] == "private_term")
            continue
        if p.suffix.lower() in TEXT_EXTS or p.name in TEXT_NAMES:
            scanned_text += 1
            txt = p.read_text(encoding="utf-8", errors="replace")
            hits.extend(scan_text(rel.as_posix(), txt))
        elif p.suffix.lower() == ".xlsx":
            scanned_xlsx += 1
            wb_f = openpyxl.load_workbook(p, read_only=True, data_only=False)
            for sname in wb_f.sheetnames:
                ws = wb_f[sname]
                for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                    for c_idx, val in enumerate(row, start=1):
                        if val is not None:
                            sval = str(val)
                            is_formula = sval.startswith("=")
                            for h in scan_text(f"{rel.as_posix()}::{sname}!R{r_idx}C{c_idx}", sval):
                                if (is_formula and h["rule"] == "private_term"
                                        and re.fullmatch(r"[A-Z]{1,3}[1-9]\d*", h["match"])
                                        and not any(h["match"] in literal for literal in
                                                    re.findall(r'''"[^"]*"|'[^']*'(?=!)''', sval))):
                                    continue
                                hits.append(h)
            wb_f.close()
            with zipfile.ZipFile(p) as zf:
                for member in zf.namelist():
                    if member.lower().endswith((".xml", ".rels")):
                        scanned_xlsx_xml += 1
                        raw_xml = zf.read(member).decode("utf-8", errors="replace")
                        if "absPath" in raw_xml:
                            hits.append({
                                "file": f"{rel.as_posix()}::{member}",
                                "line": 1,
                                "rule": "xlsx_abs_path",
                                "match": "absPath",
                                "context": "Embedded local workbook folder path (x15ac:absPath)",
                            })
                        if member.startswith(("customXml/", "xl/webextensions/")):
                            hits.append({
                                "file": f"{rel.as_posix()}::{member}",
                                "line": 1,
                                "rule": "xlsx_custom_xml_or_webext",
                                "match": member,
                                "context": "Disallowed customXml or webextension part",
                            })
                        # Scan non-worksheet XML members (docProps, workbook, sharedStrings, rels, etc.)
                        # for all LEAK_RULES; worksheet XML formula cell coordinates are scanned cell-by-cell above.
                        if not member.startswith("xl/worksheets/"):
                            hits.extend(scan_text(f"{rel.as_posix()}::{member}", raw_xml))
    counts = {
        "scanned_text_files": scanned_text,
        "scanned_xlsx_files": scanned_xlsx,
        "scanned_xlsx_xml_members": scanned_xlsx_xml,
    }
    return hits, counts


def verify_deliverables(repo_root: Path) -> dict[str, Any]:
    out_dir = repo_root / "outputs"
    cfg_path = repo_root / "config" / "parameters.yaml"
    master_csv = out_dir / "indonesia_kabupaten_514_coc_master.csv"
    long_csv = out_dir / "indonesia_kabupaten_514_coc_products_long.csv"
    summary_csv = out_dir / "indonesia_province_38_national_coc_summary.csv"
    audit_json = out_dir / "national_coc_reconciliation_audit.json"
    xlsx_path = out_dir / "Indonesia_OilPalm_Regency_COC_v1.xlsx"

    for req in (cfg_path, master_csv, long_csv, summary_csv, audit_json, xlsx_path):
        assert req.exists(), f"Missing required deliverable: {req}"

    cfg = yaml.safe_load(cfg_path.read_text(encoding="utf-8"))
    with open(master_csv, encoding="utf-8") as f:
        master_rows = list(csv.DictReader(f))
    with open(long_csv, encoding="utf-8") as f:
        long_rows = list(csv.DictReader(f))
    with open(summary_csv, encoding="utf-8") as f:
        summary_rows = list(csv.DictReader(f))
    audit = json.loads(audit_json.read_text(encoding="utf-8"))

    # 1. Master table checks (514 rows, 253 producing, unique GADM GID_2, clean non-producer peat_share)
    assert len(master_rows) == 514, f"Expected 514 master rows, got {len(master_rows)}"
    kcodes_master = [r["kabupaten_geocode"] for r in master_rows]
    assert len(set(kcodes_master)) == 514, "Duplicate kabupaten_geocode in master CSV"
    n_prod = sum(1 for r in master_rows if r["is_palm_producing"] == "1")
    assert n_prod == 253, f"Expected 253 producing kabupatens, got {n_prod}"
    prod_codes = {r["kabupaten_geocode"] for r in master_rows if r["is_palm_producing"] == "1"}

    non_blank_gids = [r["gid_2_gadm41"] for r in master_rows if r.get("gid_2_gadm41", "").strip()]
    assert len(non_blank_gids) == len(set(non_blank_gids)), (
        f"Duplicate non-blank gid_2_gadm41 detected ({len(non_blank_gids) - len(set(non_blank_gids))} collisions)"
    )
    bad_nonprod_peat = [
        r["kabupaten_geocode"] for r in master_rows
        if r["is_palm_producing"] == "0" and r.get("peat_share", "").strip() != ""
    ]
    assert not bad_nonprod_peat, f"Non-producing rows have populated peat_share: {bad_nonprod_peat[:5]}"

    # 2. Long CSV key uniqueness and direct Gate 1-3 conservation check from long_rows itself
    assert len(long_rows) == 253 * 4 * 11, f"Expected 11,132 long rows, got {len(long_rows)}"
    expected_tracks = {"economic", "hybrid", "full_chain_energy", "full_chain_mass"}
    expected_prods = ["FFB", "CPO", "PKO", "PKM", "PKS", "RBDPO", "PFAD", "RBDPKO", "PKFAD", "FAME", "Crude_Glycerine"]
    long_index: dict[tuple[str, str, str], dict[str, str]] = {}
    for r in long_rows:
        key = (r["kabupaten_geocode"], r["allocation_track"], r["product"])
        assert key not in long_index, f"Duplicate long_rows key: {key}"
        long_index[key] = r
    assert len(long_index) == 11132
    assert {k[0] for k in long_index} == prod_codes, "long_rows kabupaten_geocode set != producing master set"
    assert {k[1] for k in long_index} == expected_tracks, "long_rows allocation_track set mismatch"
    assert {k[2] for k in long_index} == set(expected_prods), "long_rows product set mismatch"

    cpa = cfg["co_product_allocation"]
    m1 = cpa["mill_kcp_exiting_per_ffb"]
    m2 = cpa["refining_mass_balance"]
    m3 = cpa["transesterification_mass_balance"]
    y_cpo = float(m1["oer_cpo"])
    y_pko = float(m1["pko"])
    y_pkm = float(m1["pkm"])
    y_pks = float(m1["pks_exiting_export_floor"])
    y_rbdpo = float(m2["rbdpo_per_cpo"])
    y_pfad = float(m2["pfad_per_cpo"])
    y_rbdpko = float(m2["rbdpko_per_pko"])
    y_pkfad = float(m2["pkfad_per_pko"])
    y_fame = float(m3["fame_per_rbdpo"])
    y_glyc = float(m3["glycerine_per_rbdpo"])

    max_gate_err = 0.0
    for kcode in prod_codes:
        for trk in expected_tracks:
            val = lambda p: float(long_index[(kcode, trk, p)]["coc_trackB_25yr_primary_total_tco2e_t"])
            c_ffb = val("FFB")
            if c_ffb <= 0:
                raise AssertionError(f"Non-positive FFB COC for {kcode}/{trk}: {c_ffb}")
            g1 = (y_cpo * val("CPO") + y_pko * val("PKO") + y_pkm * val("PKM") + y_pks * val("PKS")) / c_ffb
            g2 = (
                y_cpo * (y_rbdpo * val("RBDPO") + y_pfad * val("PFAD"))
                + y_pko * (y_rbdpko * val("RBDPKO") + y_pkfad * val("PKFAD"))
                + y_pkm * val("PKM")
                + y_pks * val("PKS")
            ) / c_ffb
            g3 = (
                y_cpo * (y_rbdpo * (y_fame * val("FAME") + y_glyc * val("Crude_Glycerine")) + y_pfad * val("PFAD"))
                + y_pko * (y_rbdpko * val("RBDPKO") + y_pkfad * val("PKFAD"))
                + y_pkm * val("PKM")
                + y_pks * val("PKS")
            ) / c_ffb
            err = max(abs(g1 - 1.0), abs(g2 - 1.0), abs(g3 - 1.0))
            if err > max_gate_err:
                max_gate_err = err
            assert err < 1e-3, f"Direct long_rows conservation failed at {kcode}/{trk}: g1={g1:.6f}, g2={g2:.6f}, g3={g3:.6f}"

    # Verify audit JSON conservation = 1.000000 across all 4 tracks & all 3 gates
    for track, gates in audit["allocation_audit"]["conservation_checks"].items():
        for gname, gval in gates.items():
            assert abs(float(gval) - 1.0) < 1e-9, f"Audit conservation failed for {track}.{gname}: {gval}"

    assert len(summary_rows) == 39, f"Expected 39 summary rows (38 provinces + national), got {len(summary_rows)}"

    # 3. Verify XLSX formulas, caches, Checks (27/27 + Master Gate), hidden parts, comments, external links
    wb_f = openpyxl.load_workbook(xlsx_path, data_only=False)
    wb_v = openpyxl.load_workbook(xlsx_path, data_only=True)
    assert len(wb_f.sheetnames) == 8, f"Expected 8 sheets, got {len(wb_f.sheetnames)}"

    n_formulas = 0
    n_errors = 0
    n_missing = 0
    n_comments = 0
    hidden_sheets: list[str] = []
    ext_links = len(getattr(wb_f, "_external_links", []))
    for sname in wb_f.sheetnames:
        wsf = wb_f[sname]
        wsv = wb_v[sname]
        if wsf.sheet_state != "visible":
            hidden_sheets.append(sname)
        for rf, rv in zip(wsf.iter_rows(), wsv.iter_rows()):
            for cf, cv in zip(rf, rv):
                if cf.comment is not None:
                    n_comments += 1
                if isinstance(cf.value, str) and cf.value.startswith("="):
                    n_formulas += 1
                    if cv.value is None:
                        n_missing += 1
                if cv.data_type == "e" or (isinstance(cv.value, str) and cv.value.startswith("#")):
                    n_errors += 1

    ws_chk = wb_v["Checks"]
    checks_passed = sum(1 for r in range(4, 31) if ws_chk.cell(row=r, column=6).value is True)
    master_gate = ws_chk.cell(row=31, column=6).value

    assert n_errors == 0, f"XLSX has {n_errors} error cells"
    assert n_missing == 0, f"XLSX has {n_missing} missing caches"
    assert n_comments == 0, f"XLSX has {n_comments} comments"
    assert not hidden_sheets, f"XLSX has hidden sheets: {hidden_sheets}"
    assert ext_links == 0, f"XLSX has {ext_links} external workbook links"
    assert checks_passed == 27 and master_gate is True, f"Checks failed: {checks_passed}/27, master={master_gate}"

    # 4. Cross-verify national headline parity (Track B and Track A) between summary CSV and XLSX
    nat_csv = [r for r in summary_rows if r["province_geocode"] == "00"][0]
    ws_s = wb_v["Summary_National_Provinces"]
    assert abs(float(ws_s["O42"].value) - float(nat_csv["lu_coc_trackB_25yr_primary_total_mtco2_yr"])) < 0.005
    assert abs(float(ws_s["P42"].value) - float(nat_csv["lu_coc_trackA_4pct_ipcc_peat_total_mtco2_yr"])) < 0.005
    assert abs(float(ws_s["X42"].value) - float(nat_csv["coc_cpo_econ_tb25_primary_tco2e_t"])) < 0.005
    assert abs(float(ws_s["AA42"].value) - float(nat_csv["coc_cpo_econ_ta4_ipcc_tco2e_t"])) < 0.005
    assert abs(float(ws_s["AD42"].value) - float(nat_csv["coc_fame_econ_tb25_primary_gco2e_mj"])) < 0.15

    # 5. Full 253 x 11 = 2,783 district-product + 253 FAME g/MJ parity between long CSV and XLSX
    ws_kp = wb_v["Kabupaten_11Products_Econ"]
    max_dp_rel = 0.0
    max_fmj_abs = 0.0
    checked_dp = 0
    for r in range(4, 257):
        kcode = str(ws_kp.cell(row=r, column=1).value)
        for pi, pname in enumerate(expected_prods):
            xv = float(ws_kp.cell(row=r, column=6 + pi).value)
            cv = float(long_index[(kcode, "economic", pname)]["coc_trackB_25yr_primary_total_tco2e_t"])
            rd = abs(xv - cv) / max(abs(cv), 1e-12)
            if rd > max_dp_rel:
                max_dp_rel = rd
            assert rd < 0.0005 and abs(xv - cv) < 0.01, (
                f"XLSX/CSV district-product mismatch at {kcode}/{pname}: xlsx={xv:.6f}, csv={cv:.6f} (rel={rd:.4%})"
            )
            checked_dp += 1
        xfmj = float(ws_kp.cell(row=r, column=17).value)
        cfmj = float(long_index[(kcode, "economic", "FAME")]["fame_trackB_25yr_primary_gco2e_mj"])
        ad_fmj = abs(xfmj - cfmj)
        if ad_fmj > max_fmj_abs:
            max_fmj_abs = ad_fmj
        assert ad_fmj < 0.2, f"XLSX/CSV FAME g/MJ mismatch at {kcode}: xlsx={xfmj:.3f}, csv={cfmj:.3f}"

    return {
        "master_rows": len(master_rows),
        "producing_kabupatens": n_prod,
        "unique_gadm_gid2": len(non_blank_gids),
        "long_rows": len(long_rows),
        "summary_rows": len(summary_rows),
        "direct_long_max_gate_err": round(max_gate_err, 8),
        "xlsx_sheets": len(wb_f.sheetnames),
        "xlsx_formulas": n_formulas,
        "xlsx_errors": n_errors,
        "xlsx_missing_caches": n_missing,
        "xlsx_checks_true": checks_passed,
        "xlsx_master_gate": master_gate,
        "xlsx_csv_cells_verified": checked_dp + 253,
        "xlsx_csv_max_rel_diff": round(max_dp_rel, 8),
        "xlsx_csv_max_fmj_abs": round(max_fmj_abs, 4),
    }


def write_manifest(repo_root: Path, stats: dict[str, Any]) -> Path:
    out_dir = repo_root / "outputs"
    tracked = [
        "outputs/Indonesia_OilPalm_Regency_COC_v1.xlsx",
        "outputs/indonesia_kabupaten_514_coc_master.csv",
        "outputs/indonesia_kabupaten_514_coc_products_long.csv",
        "outputs/indonesia_province_38_national_coc_summary.csv",
        "outputs/national_coc_reconciliation_audit.json",
        "config/parameters.yaml",
        "docs/METHODOLOGY.md",
        "docs/DATA_DICTIONARY.md",
        "docs/SOURCES_AND_PROVENANCE.md",
        "docs/VERIFICATION_AND_AUDIT.md",
    ]
    entries = []
    for rel in tracked:
        p = repo_root / rel
        if p.exists():
            entries.append({
                "path": rel,
                "bytes": p.stat().st_size,
                "sha256": sha256_file(p),
            })
    manifest = {
        "dataset": "indonesia-oilpalm-regency-coc",
        "version": "1.0.0",
        "verification_summary": stats,
        "files": entries,
    }
    mpath = out_dir / "MANIFEST_SHA256.json"
    mpath.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    return mpath


def verify_manifest(repo_root: Path) -> int:
    mpath = repo_root / "outputs" / "MANIFEST_SHA256.json"
    assert mpath.exists(), f"Manifest not found: {mpath}"
    manifest = json.loads(mpath.read_text(encoding="utf-8"))
    files = manifest.get("files", [])
    assert files, "Manifest files list is empty"
    for entry in files:
        rel = entry["path"]
        p = repo_root / rel
        assert p.exists(), f"Manifest file missing on disk: {rel}"
        actual_bytes = p.stat().st_size
        actual_sha = sha256_file(p)
        assert actual_bytes == entry["bytes"], f"Manifest byte size mismatch for {rel}: {actual_bytes} != {entry['bytes']}"
        assert actual_sha == entry["sha256"], f"Manifest SHA-256 mismatch for {rel}: {actual_sha} != {entry['sha256']}"
    return len(files)


def run_negative_self_test() -> None:
    """Negative-probe suite: verify leak scanner, XLSX XML metadata scan, product-factor
    corruption detection, and manifest SHA-256 tamper detection all fail loudly."""
    with tempfile.TemporaryDirectory(prefix="verify_release_selftest_") as tmp_str:
        td = Path(tmp_str)
        # Probe A: Text leak classes
        probe = td / "probe.md"
        probe.write_text(
            "/home/example/notes.csv\n"
            "C:\\Users\\example\\notes.csv\n"
            "Q_8_EXAMPLE and DEC-1234\n"
            "Prepared by internal tooling\n"
            "Citation TODO before release.\n"
            "Built on workstation-sample.\n",
            encoding="utf-8",
        )
        # Probe B: XLSX metadata XML leak (docProps/core.xml)
        wb_probe = openpyxl.Workbook()
        wb_probe.properties.creator = "local-user-example"
        wb_probe.save(td / "meta_leak.xlsx")

        hits, _ = scan_repository(td)
        caught_rules = {h["rule"] for h in hits}
        expected = {
            "local_unix_path",
            "local_windows_path",
            "internal_workstream",
            "internal_decision_id",
            "internal_tool_author",
            "unresolved_placeholder",
            "host_or_user_token",
        }
        missing = expected - caught_rules
        assert not missing, f"Self-test FAILED — scanner missed text rules: {missing} (got {caught_rules})"
        xlsx_meta_caught = any("meta_leak.xlsx::docProps/core.xml" in h["file"] for h in hits)
        assert xlsx_meta_caught, "Self-test FAILED — XLSX metadata XML leak (docProps/core.xml) was not caught!"

        # Probe C: Single corrupted district-product factor in long CSV (Aceh Selatan 1101 CPO -> 9999)
        if (ROOT / "outputs" / "Indonesia_OilPalm_Regency_COC_v1.xlsx").exists():
            sim = td / "sim_repo"
            (sim / "outputs").mkdir(parents=True)
            (sim / "config").mkdir(parents=True)
            shutil.copy2(ROOT / "config" / "parameters.yaml", sim / "config" / "parameters.yaml")
            for fn in (
                "indonesia_kabupaten_514_coc_master.csv",
                "indonesia_kabupaten_514_coc_products_long.csv",
                "indonesia_province_38_national_coc_summary.csv",
                "national_coc_reconciliation_audit.json",
                "Indonesia_OilPalm_Regency_COC_v1.xlsx",
            ):
                shutil.copy2(ROOT / "outputs" / fn, sim / "outputs" / fn)

            # Mutate single cell (1101 economic CPO -> 9999.0000)
            lpath = sim / "outputs" / "indonesia_kabupaten_514_coc_products_long.csv"
            with open(lpath, encoding="utf-8") as f:
                rdr = csv.DictReader(f)
                fns = list(rdr.fieldnames or [])
                rows = list(rdr)
            for row in rows:
                if row["kabupaten_geocode"] == "1101" and row["allocation_track"] == "economic" and row["product"] == "CPO":
                    row["coc_trackB_25yr_primary_total_tco2e_t"] = "9999.0000"
                    break
            with open(lpath, "w", newline="", encoding="utf-8") as f:
                w = csv.DictWriter(f, fieldnames=fns)
                w.writeheader()
                w.writerows(rows)

            corrupt_caught = False
            corrupt_msg = ""
            try:
                verify_deliverables(sim)
            except AssertionError as exc:
                corrupt_msg = str(exc)
                corrupt_caught = ("conservation" in corrupt_msg.lower()) or ("mismatch" in corrupt_msg.lower())
            assert corrupt_caught, f"Self-test FAILED — corrupted 1101 economic CPO cell was not caught (msg={corrupt_msg!r})!"

            # Probe D: Tampered manifest SHA-256
            shutil.copy2(
                ROOT / "outputs" / "indonesia_kabupaten_514_coc_products_long.csv",
                sim / "outputs" / "indonesia_kabupaten_514_coc_products_long.csv",
            )
            stats_ok = verify_deliverables(sim)
            write_manifest(sim, stats_ok)
            (sim / "config" / "parameters.yaml").write_text("# tampered\n", encoding="utf-8")
            manifest_caught = False
            manifest_msg = ""
            try:
                verify_manifest(sim)
            except AssertionError as exc:
                manifest_msg = str(exc)
                manifest_caught = "mismatch" in manifest_msg.lower()
            assert manifest_caught, f"Self-test FAILED — tampered manifest file was not caught (msg={manifest_msg!r})!"

        print(
            "SELF-TEST PASSED: caught all 7 text leak classes, XLSX docProps/core.xml leak, "
            "corrupted single district-product CSV cell, and tampered manifest SHA-256."
        )


def main() -> None:
    ap = argparse.ArgumentParser(description="Run technical and external-release verification checks.")
    ap.add_argument("--write-manifest", action="store_true", help="Write outputs/MANIFEST_SHA256.json")
    ap.add_argument("--verify-manifest", action="store_true", help="Require and verify outputs/MANIFEST_SHA256.json")
    ap.add_argument("--self-test", action="store_true", help="Run negative-probe self-test and exit")
    ap.add_argument("--private-terms", type=Path, help="Local UTF-8 file of private names, one per line")
    args = ap.parse_args()
    if args.private_terms:
        if args.private_terms.resolve().is_relative_to(ROOT):
            ap.error("Keep the private terms file outside the release tree.")
        for term in args.private_terms.read_text(encoding="utf-8").splitlines():
            if term.strip():
                pattern = r"(?<!\w)" + re.escape(term.strip()) + r"(?!\w)"
                LEAK_RULES.append(("private_term", re.compile(pattern, re.I)))

    if args.self_test:
        run_negative_self_test()
        return

    stats = verify_deliverables(ROOT)
    hits, scan_counts = scan_repository(ROOT)
    stats.update(scan_counts)

    print("=== RELEASE VERIFICATION SUMMARY ===")
    for k, v in stats.items():
        print(f"  {k:<28}: {v}")
    print(f"  {'leak_scan_hits':<28}: {len(hits)}")
    if hits:
        print("\nBLOCKER — EXTERNAL RELEASE LEAK HITS DETECTED:")
        for h in hits[:40]:
            print(f"  [{h['rule']}] {h['file']}:{h['line']} match={h['match']!r} | {h['context']}")
        sys.exit(1)

    if args.write_manifest:
        mpath = write_manifest(ROOT, stats)
        print(f"  {'manifest_written':<28}: {mpath.relative_to(ROOT)}")
    elif args.verify_manifest or (ROOT / "outputs" / "MANIFEST_SHA256.json").exists():
        n_verified = verify_manifest(ROOT)
        print(f"  {'manifest_files_verified':<28}: {n_verified}")

    print("\nChecks passed: technical verification and no matching leak patterns. Manual review is still required.")


if __name__ == "__main__":
    main()
