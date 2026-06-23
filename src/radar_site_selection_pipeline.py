# radar_site_selection_pipeline.py
# Single-file radar site-selection pipeline for the thesis workflow.
# Inputs are selected by the user; scientific processing remains in-script.

from __future__ import annotations
import re
from affine import Affine
import shutil
import subprocess
import json
import sys
import platform
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path

# -----------------------------------------------------------------------------
# Runtime options
# -----------------------------------------------------------------------------
# Full run evaluates all selected candidates.
FULL_RUN = True

# Viewshed retention policy:
#   "all"  -> keep all viewsheds (max reproducibility, high disk)
#   "topk" -> keep only Top-K viewsheds (disk-friendly)
#   "none" -> keep no viewsheds (fastest/lowest disk; metrics only)
VIEWSHED_KEEP_MODE = "all"

# Optional runtime selection for viewshed retention.
try:
    import sys
    if sys.stdin is not None and sys.stdin.isatty():
        _ans = input("Viewshed keep mode? [Enter]=none, t=topk, a=all: ").strip().lower()
    else:
        _ans = ""
    if _ans in ("t", "topk"):
        VIEWSHED_KEEP_MODE = "topk"
    elif _ans in ("a", "all"):
        VIEWSHED_KEEP_MODE = "all"
    elif _ans in ("", "n", "none"):
        VIEWSHED_KEEP_MODE = "none"
    else:
        print(f"[WARN] Unknown input '{_ans}', using default: {VIEWSHED_KEEP_MODE}")
except Exception:
    pass


PROJECT_ROOT = Path(__file__).resolve().parents[1]  # IGRS_ADSB_EW


from typing import List, Tuple, Dict, Optional

import numpy as np
import pandas as pd

# Reporting table dependencies
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.formatting.rule import CellIsRule


# Geospatial dependencies
try:
    import geopandas as gpd
except Exception as e:
    raise SystemExit(f"[ERROR] geopandas import edilemedi: {e}\nKurulum: conda install -c conda-forge geopandas")

try:
    import rasterio
    from rasterio.features import rasterize, shapes
    from rasterio.transform import from_origin
    from rasterio.warp import Resampling, calculate_default_transform, reproject
except Exception as e:
    raise SystemExit(f"[ERROR] rasterio import edilemedi: {e}\nKurulum: conda install -c conda-forge rasterio")

try:
    from shapely.geometry import LineString, Point, shape
except Exception as e:
    raise SystemExit(f"[ERROR] shapely import edilemedi: {e}\nKurulum: conda install -c conda-forge shapely")

try:
    from pyproj import CRS, Transformer
except Exception as e:
    raise SystemExit(f"[ERROR] pyproj import edilemedi: {e}\nKurulum: conda install -c conda-forge pyproj")

try:
    from sklearn.neighbors import KernelDensity
except Exception as e:
    raise SystemExit(f"[ERROR] scikit-learn import edilemedi: {e}\nKurulum: conda install -c conda-forge scikit-learn")

# GUI dependencies
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, simpledialog
except Exception as e:
    raise SystemExit(f"[ERROR] tkinter yok: {e}")

# Optional layer listing support
try:
    from pyogrio.core import list_layers as ogr_list_layers
except Exception:
    ogr_list_layers = None


DEFAULT_BBOX = {"min_lon": 30.4551, "max_lon": 31.3425, "min_lat": 36.8256, "max_lat": 37.4607}


class _TeeStream:
    def __init__(self, *streams):
        self.streams = streams
    def write(self, data):
        for s in self.streams:
            try:
                s.write(data)
                s.flush()
            except Exception:
                pass
        return len(data)
    def flush(self):
        for s in self.streams:
            try:
                s.flush()
            except Exception:
                pass
    def isatty(self):
        for s in self.streams:
            try:
                return s.isatty()
            except Exception:
                continue
        return False


def _start_run_logging(log_path: Path):
    log_path = Path(log_path)
    log_path.parent.mkdir(parents=True, exist_ok=True)
    fh = open(log_path, 'w', encoding='utf-8', buffering=1)
    orig_stdout, orig_stderr = sys.stdout, sys.stderr
    sys.stdout = _TeeStream(orig_stdout, fh)
    sys.stderr = _TeeStream(orig_stderr, fh)
    print(f"[INFO] Logging to: {log_path}")
    return fh, orig_stdout, orig_stderr


def _stop_run_logging(fh, orig_stdout, orig_stderr):
    try:
        sys.stdout.flush()
        sys.stderr.flush()
    except Exception:
        pass
    sys.stdout = orig_stdout
    sys.stderr = orig_stderr
    try:
        fh.close()
    except Exception:
        pass


def write_table(df: pd.DataFrame, out_csv: Path, export_xlsx: bool = False) -> None:
    """Write CSV (utf-8-sig) and optionally an Excel-friendly XLSX sidecar."""
    out_csv = Path(out_csv)
    out_csv.parent.mkdir(parents=True, exist_ok=True)

    # Excel/TR locale friendly: UTF-8 BOM + comma separator
    try:
        df.to_csv(out_csv, index=False, encoding="utf-8-sig")
    except Exception as e:
        raise SystemExit(f"[ERROR] CSV yazılamadı ({out_csv}): {e}")

    if export_xlsx:
        out_xlsx = out_csv.with_suffix(".xlsx")
        try:
            df.to_excel(out_xlsx, index=False)
        except Exception as e:
            print(f"[WARN] XLSX yazılamadı ({out_xlsx.name}): {e}")


# ============================
# A1 (Decision Table) helpers
# ============================

def _derive_ratio_delta(df: pd.DataFrame, heights=(1000, 3000, 5000)) -> pd.DataFrame:
    """Add ratio_{h} and delta_{h} columns using Ct_{h}m and CtEW_{h}m."""
    df = df.copy()
    for h in heights:
        ct = f"Ct_{h}m"
        ctew = f"CtEW_{h}m"
        if ct in df.columns and ctew in df.columns:
            df[f"ratio_{h}"] = df[ct] / df[ct]  # temp to keep dtype
            df[f"ratio_{h}"] = df[ctew] / df[ct]
            df[f"delta_{h}"] = df[ct] - df[ctew]
    return df

def _rank_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Compute rank_EW, rank_base, delta_rank, abs_delta_rank (1=best)."""
    df = df.copy()
    if "S" not in df.columns:
        df["S"] = df["S_baseline"]
    df["rank_EW"] = df["S"].rank(ascending=False, method="min", na_option="bottom")
    df["rank_base"] = df["S_baseline"].rank(ascending=False, method="min", na_option="bottom")
    df["rank_EW"] = df["rank_EW"].fillna(10**9).astype(int)
    df["rank_base"] = df["rank_base"].fillna(10**9).astype(int)
    df["delta_rank"] = df["rank_EW"] - df["rank_base"]
    df["abs_delta_rank"] = df["delta_rank"].abs()
    return df

def _apply_delta_rank_coloring(xlsx_path: Path, sheet_name: str = None, delta_col_name: str = "delta_rank") -> None:
    """
    Colorize delta_rank column:
      - delta_rank > 0  : red shades (worse under EW)
      - delta_rank < 0  : green shades (better under EW)
      - 0               : no fill
    Also adds a simple conditional formatting for readability.
    """
    xlsx_path = Path(xlsx_path)
    if not xlsx_path.exists():
        return

    wb = load_workbook(xlsx_path)
    ws = wb[sheet_name] if sheet_name and sheet_name in wb.sheetnames else wb.active

    # Find delta_rank column index by header row (row 1)
    headers = [cell.value for cell in ws[1]]
    if delta_col_name not in headers:
        wb.close()
        return
    col_idx = headers.index(delta_col_name) + 1

    # Define fills (light/medium/dark)
    green_light = PatternFill("solid", fgColor="C6EFCE")
    green_med   = PatternFill("solid", fgColor="A9D08E")
    green_dark  = PatternFill("solid", fgColor="70AD47")

    red_light   = PatternFill("solid", fgColor="FFC7CE")
    red_med     = PatternFill("solid", fgColor="F4B183")
    red_dark    = PatternFill("solid", fgColor="C00000")

    # Apply per-cell fill by magnitude
    for row in range(2, ws.max_row + 1):
        cell = ws.cell(row=row, column=col_idx)
        v = cell.value
        if v is None:
            continue
        try:
            v_int = int(v)
        except Exception:
            continue
        if v_int == 0:
            continue
        mag = abs(v_int)
        if v_int < 0:
            cell.fill = green_dark if mag >= 30 else green_med if mag >= 15 else green_light
        else:
            cell.fill = red_dark if mag >= 30 else red_med if mag >= 15 else red_light

    # Add conditional formatting rules (optional, complements manual fill if user edits)
    col_letter = ws.cell(row=1, column=col_idx).column_letter
    rng = f"{col_letter}2:{col_letter}{ws.max_row}"
    ws.conditional_formatting.add(rng, CellIsRule(operator='greaterThan', formula=['0'], fill=red_light))
    ws.conditional_formatting.add(rng, CellIsRule(operator='lessThan', formula=['0'], fill=green_light))

    wb.save(xlsx_path)
    wb.close()

def write_a1_tables_from_candidate_scores(candidate_scores_csv: Path, out_dir: Path, topn: int = 10, heights=(1000, 3000, 5000)) -> dict:
    """
    Build AŞAMA-1 decision tables from candidate_scores_baseline.csv and write CSV+XLSX (colored).
    Returns paths dict.
    """
    candidate_scores_csv = Path(candidate_scores_csv)
    out_dir = Path(out_dir)
    # Normalize heights to integer meters (column suffixes like Ct_3000m)
    heights = tuple(int(round(float(h))) for h in heights)

    out_dir.mkdir(parents=True, exist_ok=True)

    df = pd.read_csv(candidate_scores_csv)
    needed = {"cand_id", "x", "y", "S_baseline"}
    missing = needed - set(df.columns)
    if missing:
        raise SystemExit(f"[ERROR] A1: Eksik kolonlar: {sorted(missing)}")
    if "S" not in df.columns:
        df["S"] = df["S_baseline"]

    # Derive ratio/delta for requested heights (if columns exist)
    df = _derive_ratio_delta(df, heights=heights)
    df = _rank_columns(df)

    # Correlations
    spearman = df["rank_base"].corr(df["rank_EW"], method="spearman")
    kendall  = df["rank_base"].corr(df["rank_EW"], method="kendall")

    top_base = df.sort_values(["rank_base", "cand_id"]).head(topn).copy()
    top_ew   = df.sort_values(["rank_EW", "cand_id"]).head(topn).copy()
    top_base["list"] = f"Top{topn}_baseline"
    top_ew["list"]   = f"Top{topn}_EW"

    base_cols = ["list", "cand_id", "x", "y", "S_baseline", "S", "rank_base", "rank_EW", "delta_rank"]
    for h in heights:
        if f"ratio_{h}" in df.columns: base_cols.append(f"ratio_{h}")
        if f"delta_{h}" in df.columns: base_cols.append(f"delta_{h}")

    top_union = pd.concat([top_base, top_ew], ignore_index=True)[base_cols]
    top_union = top_union.sort_values(["list", "rank_base", "rank_EW", "cand_id"])

    movers = df.sort_values(["abs_delta_rank", "cand_id"], ascending=[False, True]).head(20).copy()
    mover_cols = ["cand_id", "x", "y", "S_baseline", "S", "rank_base", "rank_EW", "delta_rank"]
    for h in heights:
        if f"ratio_{h}" in df.columns: mover_cols.append(f"ratio_{h}")
        if f"delta_{h}" in df.columns: mover_cols.append(f"delta_{h}")
        ct = f"Ct_{h}m"
        ctew = f"CtEW_{h}m"
        if ct in df.columns: mover_cols.append(ct)
        if ctew in df.columns: mover_cols.append(ctew)
    movers = movers[mover_cols]

    top5 = df.sort_values(["rank_EW", "cand_id"]).head(5).copy()
    top5_cols = ["cand_id", "x", "y", "S_baseline", "S", "rank_base", "rank_EW", "delta_rank"]
    for h in heights:
        if f"ratio_{h}" in df.columns: top5_cols.append(f"ratio_{h}")
        if f"delta_{h}" in df.columns: top5_cols.append(f"delta_{h}")
        ct = f"Ct_{h}m"
        ctew = f"CtEW_{h}m"
        if ct in df.columns: top5_cols.append(ct)
        if ctew in df.columns: top5_cols.append(ctew)
    top5 = top5[top5_cols]

    # Write CSV+XLSX using existing write_table() helper
    p_top = out_dir / f"A1_top{topn}_baseline_vs_EW.csv"
    p_mov = out_dir / "A1_deltaRank_top20.csv"
    p_t5  = out_dir / "A1_top5_summary.csv"
    p_txt = out_dir / "A1_rank_corr.txt"

    write_table(top_union, p_top, export_xlsx=True)
    write_table(movers, p_mov, export_xlsx=True)
    write_table(top5, p_t5, export_xlsx=True)

    overlap = sorted(list(set(top_base["cand_id"]).intersection(set(top_ew["cand_id"]))))
    with open(p_txt, "w", encoding="utf-8") as f:
        f.write(f"Spearman(rank_base, rank_EW) = {spearman:.6f}\n")
        f.write(f"Kendall(rank_base, rank_EW)  = {kendall:.6f}\n")
        f.write(f"N = {len(df)} candidates\n")
        f.write(f"Top{topn} overlap (baseline vs EW) count = {len(overlap)}\n")
        f.write(f"Overlap cand_id = {overlap}\n")

    # Apply coloring to XLSX sidecars (delta_rank)
    _apply_delta_rank_coloring(p_top.with_suffix(".xlsx"), delta_col_name="delta_rank")
    _apply_delta_rank_coloring(p_mov.with_suffix(".xlsx"), delta_col_name="delta_rank")
    _apply_delta_rank_coloring(p_t5.with_suffix(".xlsx"), delta_col_name="delta_rank")

    return {
        "top_union_csv": str(p_top),
        "movers_csv": str(p_mov),
        "top5_csv": str(p_t5),
        "corr_txt": str(p_txt),
        "top_union_xlsx": str(p_top.with_suffix(".xlsx")),
        "movers_xlsx": str(p_mov.with_suffix(".xlsx")),
        "top5_xlsx": str(p_t5.with_suffix(".xlsx")),
    }


def _safe_decode(b: Optional[bytes]) -> str:
    if not b:
        return ""
    for enc in ("utf-8", "cp1254", "cp1252"):
        try:
            return b.decode(enc, errors="replace")
        except Exception:
            pass
    return b.decode(errors="replace")


def _ask_float(title: str, prompt: str, default: float) -> float:
    v = simpledialog.askstring(title, prompt, initialvalue=str(default))
    if v is None or v.strip() == "":
        return float(default)
    return float(v.strip().replace(",", "."))


def _ask_int(title: str, prompt: str, default: int) -> int:
    v = simpledialog.askstring(title, prompt, initialvalue=str(default))
    if v is None or v.strip() == "":
        return int(default)
    return int(float(v.strip().replace(",", ".")))


def _ask_float_list(title: str, prompt: str, default_list: List[float]) -> List[float]:
    initial = ",".join(str(int(x)) if float(x).is_integer() else str(x) for x in default_list)
    v = simpledialog.askstring(title, prompt, initialvalue=initial)
    if v is None or v.strip() == "":
        return list(default_list)
    s = v.strip()
    parts = re.split(r"[;,]+", s)
    out = []
    for part in parts:
        part = part.strip()
        if not part:
            continue
        out.append(float(part.replace(",", ".")))
    return out


def _choose_dir(title: str, err_msg: str) -> Path:
    p = filedialog.askdirectory(title=title)
    if not p:
        raise SystemExit(err_msg)
    return Path(p)


def _choose_file(title: str, filetypes, err_msg: str) -> Path:
    p = filedialog.askopenfilename(title=title, filetypes=filetypes)
    if not p:
        raise SystemExit(err_msg)
    return Path(p)


def _choose_files(title: str, filetypes, err_msg: str) -> List[Path]:
    files = filedialog.askopenfilenames(title=title, filetypes=filetypes)
    if not files:
        raise SystemExit(err_msg)
    return [Path(f) for f in files]


@dataclass
class Params:
    # Preprocessing options
    apply_bbox: bool = True
    bbox: dict = None
    dedup: bool = True

    # Tracks and KDE options
    min_points: int = 30
    epsilon_m: float = 250.0
    pixel_m: float = 250.0
    pad_m: float = 2000.0
    bandwidth_m: float = 1000.0
    sample_max: int = 250000

    # KDE weighting
    kde_weight_mode: str = "per_aircraft"   # "per_point" or "per_aircraft"
    per_aircraft_cap: int = 1500         

    # Hotspot extraction
    p95: float = 95.0
    # Candidate generation
    grid_m: float = 1000.0
    top_quantile: float = 0.80
    max_candidates: int = 20000
    N: int = 200

    # Candidate sampling
    cand_sampling_mode: str = "stratified"  # "top" or "stratified"
    cand_bins: int = 5


    # Slope filtering
    use_slope_mask: bool = True
    slope_max_pct: float = 26.8

    # Viewshed processing
    max_distance: float = 60000.0
    observer_height: float = 10.0
    force_viewshed_recompute: bool = False  # Ignore cached viewsheds when enabled.
    prune_viewshed_cache: bool = True  # Remove stale viewshed cache files.
    export_xlsx: bool = True  # Write Excel sidecars for key tables.
    target_heights: List[float] = None  # Multiple target heights.

    # Target-height aggregation
    target_weight_mode: str = "auto"  # "auto" or "equal"
    target_height_weights: List[float] = None  # Manual weights aligned with target_heights.
    topk: int = 3

    # Jammer / EW mode
    ew_mode: str = "OMNI"  # "OFF" | "OMNI" | "TERRAIN_LOS"
    omni_r_km: float = 25.0
    omni_alpha: float = 0.5  # 0..1

    # Terrain-aware jammer model
    jam_x: float = 579246.0
    jam_y: float = 4109437.0
    jam_height: float = 10.0  # Jammer antenna height in meters.
    j0: float = 0.8
    d_decay: float = 15000.0
    h_decay: float = 12000.0
    hard_cut: float = 0.0

    # QGIS layout export
    export_qgis_layouts: bool = True
    qgis_template_qgz: str = ""
    qgis_layout_name: str = "layout_main"
    qgis_process_path: str = ""  # auto-detect if empty


def make_output_tree(base_processed: Path) -> Dict[str, Path]:
    """Create the standard output directory tree."""
    base_processed = Path(base_processed)
    base_processed.mkdir(parents=True, exist_ok=True)
    d = {
        "processed": base_processed,
        "viewshed": base_processed / "_viewshed_runs",
        "rasters": base_processed / "rasters",
        "slope": base_processed / "rasters" / "slope",
        "vectors": base_processed / "vectors",
        "reports": base_processed / "reports",
        "tables": base_processed / "tables",
        "qgis_vis": base_processed / "_QGIS_VIS",
    }
    for p in d.values():
        p.mkdir(parents=True, exist_ok=True)
    return d


def detect_qgis_process_cmd(user_cmd: str = "") -> str:
    """Return a working qgis_process command on Windows/Linux.
    Priority: user_cmd -> PATH -> common OSGeo4W/QGIS locations.
    """
    import os
    import shutil

    # 1) user provided
    if user_cmd:
        return user_cmd

    # 2) env override
    env_cmd = os.environ.get("QGIS_PROCESS_CMD", "").strip()
    if env_cmd:
        return env_cmd

    # 3) PATH
    which = shutil.which("qgis_process")
    if which:
        return "qgis_process"

    # 4) common Windows locations (OSGeo4W + QGIS)
    candidates = [
        r"C:\OSGeo4W\bin\qgis_process-qgis-ltr.bat",
        r"C:\OSGeo4W\bin\qgis_process-qgis.bat",
        r"C:\OSGeo4W64\bin\qgis_process-qgis-ltr.bat",
        r"C:\OSGeo4W64\bin\qgis_process-qgis.bat",
        r"C:\Program Files\QGIS 3.34.0\bin\qgis_process.exe",
        r"C:\Program Files\QGIS 3.34.0\bin\qgis_process.bat",
        r"C:\Program Files\QGIS 3.36.0\bin\qgis_process.exe",
        r"C:\Program Files\QGIS 3.36.0\bin\qgis_process.bat",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c

    # Default command name.
    return "qgis_process"

def export_layout_with_qgis_process(project_qgz: Path, layout_name: str, out_png: Path, out_pdf: Path, qgis_process_cmd: str = "qgis_process") -> None:
    """Export a named QGIS layout to PNG and PDF."""
    import shutil
    import subprocess

    cmd = shutil.which(qgis_process_cmd) or qgis_process_cmd
    if cmd is None:
        print("[WARN] qgis_process not found; skipping QGIS layout export.")
        return

    out_png.parent.mkdir(parents=True, exist_ok=True)
    out_pdf.parent.mkdir(parents=True, exist_ok=True)

    # Try a couple of common algorithm ids depending on QGIS version.
    # Try compatible algorithm identifiers across QGIS versions.
    candidates = [
        ("native:printlayouttoimage", {"LAYOUT": layout_name, "OUTPUT": str(out_png)}),
        ("native:printlayouttopdf", {"LAYOUT": layout_name, "OUTPUT": str(out_pdf)}),
        ("qgis:printlayouttoimage", {"LAYOUT": layout_name, "OUTPUT": str(out_png)}),
        ("qgis:printlayouttopdf", {"LAYOUT": layout_name, "OUTPUT": str(out_pdf)}),
    ]

    def run_algo(algo_id: str, params: dict) -> bool:
        # qgis_process run <algo> -- <param>=<value> ... --PROJECT_PATH=<qgz>
        base = [cmd, "run", algo_id, f"--PROJECT_PATH={str(project_qgz)}"]
        for k, v in params.items():
            base.append(f"--{k}={v}")
        try:
            r = subprocess.run(base, capture_output=True, text=True, check=True)
            return True
        except Exception as e:
            msg = getattr(e, "stderr", "") or ""
            if hasattr(e, "stdout") and e.stdout:
                msg += "\n" + e.stdout
            print(f"[WARN] qgis_process failed for {algo_id}: {e}")
            if msg.strip():
                print(msg.strip()[:800])
            return False

    # Export image
    ok_img = False
    ok_pdf = False
    for algo_id, params in candidates:
        if "image" in algo_id and not ok_img:
            ok_img = run_algo(algo_id, params)
        if "pdf" in algo_id and not ok_pdf:
            ok_pdf = run_algo(algo_id, params)
        if ok_img and ok_pdf:
            break

    if not ok_img:
        print("[WARN] Could not export layout to image; check layout name and qgis_process algorithm availability.")
    if not ok_pdf:
        print("[WARN] Could not export layout to PDF; check layout name and qgis_process algorithm availability.")


def populate_latest_layers(tree: Dict[str, Path], params: Params) -> None:
    """Populate stable latest/layers files for the QGIS template."""
    qgis_vis_root = tree["qgis_vis"]
    latest_dir = qgis_vis_root / "latest"
    layers_dir = latest_dir / "layers"
    exports_dir = latest_dir / "exports"
    layers_dir.mkdir(parents=True, exist_ok=True)
    exports_dir.mkdir(parents=True, exist_ok=True)

    # Map generated outputs to stable template filenames.
    produced_to_stable = []

    # KDE raster
    kde = tree["rasters"] / f"heatmap_kde_tm30_bw{int(params.bandwidth_m)}m.tif"
    produced_to_stable.append((kde, layers_dir / "kde.tif"))

    # Hotspot polygon
    hotspot = tree["vectors"] / f"hotspot_p95_bw{int(params.bandwidth_m)}m.gpkg"
    produced_to_stable.append((hotspot, layers_dir / "hotspot.gpkg"))

    # Candidate grid
    cand_candidates = sorted(tree['vectors'].glob('candidates_grid_*m_top*pct.gpkg'), key=lambda p: p.stat().st_mtime, reverse=True)
    cand = cand_candidates[0] if cand_candidates else (tree['vectors'] / 'candidates.gpkg')
    produced_to_stable.append((cand, layers_dir / "candidates.gpkg"))

    # Scores and Top-K outputs
    scores = tree["tables"] / "candidate_scores_baseline.csv"
    produced_to_stable.append((scores, layers_dir / "candidate_scores.csv"))

    top_gpkg = tree["vectors"] / f"top{params.topk}_points.gpkg"
    if not top_gpkg.exists():
        top_gpkg = tree["vectors"] / f"top{params.topk}.gpkg"
    produced_to_stable.append((top_gpkg, layers_dir / "topk_points.gpkg"))

    top_csv = tree["tables"] / f"top{params.topk}_points.csv"
    produced_to_stable.append((top_csv, layers_dir / "topk_points.csv"))

    copied = 0
    missing = []
    for src, dst in produced_to_stable:
        if src.exists():
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)
            copied += 1
        else:
            missing.append(str(src))

    print(f"[QGIS_VIS] latest/layers populated: copied={copied}, dir={layers_dir}")
    if missing:
        print("[QGIS_VIS] missing (not copied) files:")
        for m in missing:
            print("  -", m)

def prune_viewshed_runs_keep_topk(tree: Dict[str, Path], topk_ids: List[int]) -> None:
    """Keep only Top-K viewshed rasters in the run cache."""
    root = tree["viewshed"]
    if not root.exists():
        return

    keep_tokens = [str(i) for i in topk_ids]
    removed = 0
    kept = 0

    for p in root.glob("*.tif"):
        name = p.name
        if any(tok in name for tok in keep_tokens):
            kept += 1
            continue
        try:
            p.unlink()
            removed += 1
        except Exception:
            pass

    print(f"[CLEAN] _viewshed_runs kept={kept} removed={removed} dir={root}")


def update_latest_qgis_project_and_exports(tree: Dict[str, Path], params: Params) -> None:
    """
    If a QGIS template project exists, copy it into qgis_vis/latest/project.qgz
    and export the named layout to qgis_vis/latest/exports.
    Assumption: the template project already points to qgis_vis/latest/layers/* (stable filenames).
    """
    template = Path(params.qgis_template_qgz)
    latest = tree["qgis_vis"] / "latest"
    out_project = latest / "project.qgz"
    exports_dir = latest / "exports"

    if not params.export_qgis_layouts:
        return
    if not template.exists():
        print(f"[WARN] QGIS template not found: {template}. Skipping QGIS export.")
        return

    latest.mkdir(parents=True, exist_ok=True)
    exports_dir.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template, out_project)

    export_layout_with_qgis_process(
        project_qgz=out_project,
        layout_name=params.qgis_layout_name,
        out_png=exports_dir / "layout_main.png",
        out_pdf=exports_dir / "layout_main.pdf",
        qgis_process_cmd=params.qgis_process_path,
    )


def write_run_reports(tree: Dict[str, Path], params: Params, inputs: Dict[str, object], outputs: Dict[str, object]) -> Tuple[Path, Path]:
    """Write run_config.json and run_summary.txt for reproducibility."""
    reports_dir = tree["reports"]
    reports_dir.mkdir(parents=True, exist_ok=True)

    run_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cfg = {
        "run_time_local": run_time,
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "script": Path(__file__).name,
        "params": params.__dict__,
        "inputs": inputs,
        "outputs": outputs,
    }

    cfg_path = reports_dir / "run_config.json"
    cfg_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")

    # Human-readable summary
    lines = []
    lines.append(f"RUN TIME (local): {run_time}")
    lines.append(f"SCRIPT: {cfg['script']}")
    lines.append(f"PYTHON: {cfg['python']}")
    lines.append(f"PLATFORM: {cfg['platform']}")
    lines.append("")
    lines.append("PARAMS:")
    for k, v in sorted(params.__dict__.items()):
        lines.append(f"  - {k}: {v}")
    # EW quick summary
    lines.append("")
    lines.append("EW SUMMARY:")
    lines.append(f"  - ew_mode: {params.ew_mode}")
    if params.ew_mode == 'OMNI':
        lines.append(f"  - omni_r_km: {params.omni_r_km}")
        lines.append(f"  - omni_alpha: {params.omni_alpha}")
    elif params.ew_mode == 'TERRAIN_LOS':
        lines.append(f"  - jammer_point: ({params.jam_x}, {params.jam_y})")
        lines.append(f"  - jam_height: {params.jam_height}")
        lines.append(f"  - j0: {params.j0}")
        lines.append(f"  - d_decay: {params.d_decay}")
        lines.append(f"  - h_decay: {params.h_decay}")
        lines.append(f"  - hard_cut: {params.hard_cut}")
    lines.append("")
    lines.append("")
    lines.append("INPUTS:")
    for k, v in sorted(inputs.items()):
        lines.append(f"  - {k}: {v}")
    lines.append("")
    lines.append("OUTPUTS:")
    for k, v in sorted(outputs.items()):
        lines.append(f"  - {k}: {v}")
    lines.append("")
    lines.append("METRICS DEFINITIONS:")
    lines.append("  - Ct   = covered KDE mass / total KDE mass (within eval_mask)")
    lines.append("  - Cp   = covered area / AOI area (within eval_mask)")
    lines.append("  - Pb   = 1 - Cp")
    lines.append("  - CtEW = EW-adjusted covered KDE mass / total KDE mass (within eval_mask)")
    lines.append("  - eval_mask = AOI mask intersect valid KDE pixels (nodata/NaN excluded)")
    summary_path = reports_dir / "run_summary.txt"
    summary_path.write_text("\n".join(lines), encoding="utf-8")

    return cfg_path, summary_path

def ask_params() -> Params:
    p = Params()
    p.bbox = dict(DEFAULT_BBOX)

    p.apply_bbox = messagebox.askyesno("BBOX", "Ham veriye BBOX filtresi uygulansın mı?")
    p.dedup = messagebox.askyesno("Dedup", "Dedup (icao24 + fetch_time_epoch) uygulansın mı?")

    p.min_points = _ask_int("Tracks", "Track için min_points:", p.min_points)
    p.epsilon_m = _ask_float("Tracks", "Douglas–Peucker epsilon (m):", p.epsilon_m)
    p.pixel_m = _ask_float("Heatmap", "Raster pixel size (m):", p.pixel_m)
    p.pad_m = _ask_float("Heatmap", "Raster pad (m):", p.pad_m)
    p.bandwidth_m = _ask_float("KDE", "KDE bandwidth (m):", p.bandwidth_m)
    p.sample_max = _ask_int("KDE", "KDE fit max nokta (downsample):", p.sample_max)

    p.p95 = _ask_float("Hotspot", "p95 (ör: 95):", p.p95)
    p.grid_m = _ask_float("Aday grid", "Grid spacing (m):", p.grid_m)
    p.top_quantile = _ask_float("Aday filtre", "DEM quantile (0-1) ör: 0.80:", p.top_quantile)
    # Aday seçimi (default: stratified; yükseklik bias'ını azaltır)
    p.cand_sampling_mode = "stratified"
    # p.cand_bins varsayılanı Params içinde (5)


    # Slope threshold is entered as percent and converted to degrees internally.
    p.use_slope_mask = messagebox.askyesno(
        "Slope filtresi",
        "Aday üretiminde eğim (slope) filtresi uygulansın mı?\n"
        "Not: Eğim eşiğini yüzde (%) olarak gireceksin. DEM slope raster yine içerde derece olarak hesaplanır."
    )
    if p.use_slope_mask:
        p.slope_max_pct = _ask_float("Slope eşik", "Maksimum slope (%) ör: 15:", p.slope_max_pct)


    # The same maximum distance is used for radar and jammer viewsheds.
    p.max_distance = _ask_float("Viewshed", "MAX_DISTANCE (m) (örn 30000/60000):", p.max_distance)
    p.observer_height = _ask_float("Viewshed", "OBSERVER_HEIGHT (m) (örn 10):", p.observer_height)
    p.target_heights = _ask_float_list("Viewshed", "TARGET_HEIGHTS (m) örn: 1000,3000,9000", [1000.0, 3000.0, 9000.0])

    p.topk = _ask_int("TopK", "Top-K kaç nokta export edilsin?:", p.topk)

    if p.apply_bbox:
        p.bbox["min_lon"] = _ask_float("BBOX", "min_lon:", p.bbox["min_lon"])
        p.bbox["max_lon"] = _ask_float("BBOX", "max_lon:", p.bbox["max_lon"])
        p.bbox["min_lat"] = _ask_float("BBOX", "min_lat:", p.bbox["min_lat"])
        p.bbox["max_lat"] = _ask_float("BBOX", "max_lat:", p.bbox["max_lat"])

    # EW mode selection: OFF, OMNI, or TERRAIN_LOS.
    mode_in = simpledialog.askstring(
        "EW Mode",
        "EW mode seç: Enter=OFF, o=OMNI, t=TERRAIN_LOS\n"
        "OFF: EW yok\n"
        "o / OMNI: dairesel (mesafe-azalan) jammer\n"
        "t / TERRAIN_LOS: arazi/LOS-maskeli realist model",
        initialvalue="o" if p.ew_mode == "OMNI" else ("t" if p.ew_mode == "TERRAIN_LOS" else ""),
    )
    mode_raw = (mode_in or "").strip().lower()
    if mode_raw in ("", "off"):
        p.ew_mode = "OFF"
    elif mode_raw in ("o", "omni"):
        p.ew_mode = "OMNI"
    elif mode_raw in ("t", "terrain", "terrain_los"):
        p.ew_mode = "TERRAIN_LOS"
    else:
        messagebox.showwarning("EW Mode", f"Geçersiz mod: {mode_in}. OFF seçildi.")
        p.ew_mode = "OFF"

    if p.ew_mode != "OFF":
        p.jam_x = _ask_float("Jammer", "jam_x (EPSG:5254):", p.jam_x)
        p.jam_y = _ask_float("Jammer", "jam_y (EPSG:5254):", p.jam_y)

        if p.ew_mode == "OMNI":
            p.omni_r_km = _ask_float("EW OMNI", "R_km (etki yarıçapı, km):", p.omni_r_km)
            p.omni_alpha = _ask_float("EW OMNI", "alpha (0..1, şiddet):", p.omni_alpha)

        elif p.ew_mode == "TERRAIN_LOS":
            p.jam_height = _ask_float("Jammer", "jammer height (m) (anten/observer):", p.jam_height)
            p.j0 = _ask_float("EW", "j0 (0..1):", p.j0)
            p.d_decay = _ask_float("EW", "d_decay (m):", p.d_decay)
            p.h_decay = _ask_float("EW", "h_decay (m):", p.h_decay)
            p.hard_cut = _ask_float("EW", "hard_cut (m) 0=kapalı:", p.hard_cut)


    # Viewshed cache controls
    p.force_viewshed_recompute = messagebox.askyesno("Viewshed Cache", "Viewshed cache yok sayılsın mı? (Yeniden hesapla)")
    p.prune_viewshed_cache = messagebox.askyesno("Viewshed Cache", "Eski viewshed cache dosyaları temizlensin mi? (Öneri: Parametrelerle oynadıysan EVET)")
    # QGIS process auto-detect
    p.qgis_process_path = detect_qgis_process_cmd(p.qgis_process_path)
    return p


def choose_processed_dir() -> Path:
    return _choose_dir("Çıktı 'data\\processed' klasörünü seç", "Processed klasörü seçilmedi.")


def choose_aoi() -> Tuple[Path, str]:
    aoi = _choose_file("AOI seç (.gpkg/.shp)", [("GPKG", "*.gpkg"), ("SHP", "*.shp"), ("All", "*.*")], "AOI seçilmedi.")
    layer = "aoi"
    if aoi.suffix.lower() == ".gpkg":
        if ogr_list_layers is not None:
            layers = ogr_list_layers(str(aoi))
            names = [l[0] for l in layers]
            layer = simpledialog.askstring("AOI layer", "AOI layer adı:", initialvalue=(names[0] if names else "aoi")) or "aoi"
        else:
            layer = simpledialog.askstring("AOI layer", "AOI layer adı:", initialvalue="aoi") or "aoi"
    return aoi, layer


def choose_dem() -> Path:
    return _choose_file("DEM seç (.tif)", [("GeoTIFF", "*.tif;*.tiff"), ("All", "*.*")], "DEM seçilmedi.")


def choose_qgis_tools() -> Tuple[Path, Path]:
    qp = _choose_file("qgis_process.exe seç", [("EXE", "*.exe"), ("All", "*.*")], "qgis_process.exe seçilmedi.")
    env = _choose_file("o4w_env.bat seç", [("BAT", "*.bat"), ("All", "*.*")], "o4w_env.bat seçilmedi.")
    return qp, env


def choose_states_csvs() -> List[Path]:
    return _choose_files("Ham OpenSky states CSV seç (çoklu)", [("CSV", "*.csv"), ("All", "*.*")], "Ham CSV seçilmedi.")


def read_aoi_union(aoi_path: Path, aoi_layer: str, target_crs):
    if aoi_path.suffix.lower() == ".gpkg":
        gdf = gpd.read_file(aoi_path, layer=aoi_layer)
    else:
        gdf = gpd.read_file(aoi_path)
    gdf = gdf.to_crs(target_crs)
    return gdf.geometry.union_all()


def mask_from_geom(geom, out_shape, transform, all_touched=False):
    return rasterize([(geom, 1)], out_shape=out_shape, transform=transform, fill=0, dtype="uint8", all_touched=all_touched).astype(bool)


def kde_mass(arr, mask, nodata):
    valid = np.isfinite(arr) & ((arr != nodata) if nodata is not None else True)
    valid = valid & (arr > 0)
    m = mask & valid
    return float(arr[m].sum()), int(m.sum())


def kde_mass_weighted(arr, weight, mask, nodata):
    """Sum of KDE mass under a fractional weight (0..1) within mask."""
    valid = np.isfinite(arr) & ((arr != nodata) if nodata is not None else True)
    valid = valid & (arr > 0)
    m = mask & valid
    w = np.asarray(weight, dtype="float32")
    return float((arr[m] * w[m]).sum()), int(m.sum())


def ensure_dem_tm30(dem_path: Path, out_dem_tm30: Path) -> Path:
    with rasterio.open(dem_path) as src:
        crs = src.crs
    if crs is None:
        raise SystemExit("[ERROR] DEM CRS tanımsız. QGIS'te Assign Projection ile CRS atayıp tekrar dene.")

    if int(crs.to_epsg() or 0) == 5254:
        return dem_path

    out_tif = out_dem_tm30
    with rasterio.open(dem_path) as src:
        dst_crs = CRS.from_epsg(5254)
        transform, width, height = calculate_default_transform(src.crs, dst_crs, src.width, src.height, *src.bounds)
        profile = src.profile.copy()
        profile.update({"crs": dst_crs, "transform": transform, "width": width, "height": height, "compress": "LZW"})
        data = src.read(1)
        dst = np.zeros((height, width), dtype=data.dtype)
        reproject(
            source=data,
            destination=dst,
            src_transform=src.transform,
            src_crs=src.crs,
            dst_transform=transform,
            dst_crs=dst_crs,
            resampling=Resampling.bilinear,
        )

    with rasterio.open(out_tif, "w", **profile) as ds:
        ds.write(dst, 1)
    print("[INFO] Reprojected DEM:", out_tif.resolve())
    return out_tif


def load_one_csv(path: Path) -> pd.DataFrame:
    df = pd.read_csv(path)
    need = {"lon", "lat", "icao24", "fetch_time_epoch"}
    miss = need - set(df.columns)
    if miss:
        raise ValueError(f"{path.name} missing columns: {miss}")
    df["session_file"] = path.name
    return df


def apply_bbox(df: pd.DataFrame, bbox: dict) -> pd.DataFrame:
    return df[
        df["lon"].between(bbox["min_lon"], bbox["max_lon"], inclusive="both")
        & df["lat"].between(bbox["min_lat"], bbox["max_lat"], inclusive="both")
    ].copy()


def merge_clean_tm30(csvs: List[Path], out_csv: Path, params: Params) -> Path:
    frames = []
    for p in csvs:
        try:
            frames.append(load_one_csv(p))
        except Exception as e:
            print(f"[WARN] Skip {p.name}: {e}")
    if not frames:
        raise SystemExit("[ERROR] Hiç CSV yüklenemedi.")

    df = pd.concat(frames, ignore_index=True)
    raw_n = len(df)
    df = df.dropna(subset=["lon", "lat", "icao24", "fetch_time_epoch"]).copy()

    if params.apply_bbox:
        before = len(df)
        df = apply_bbox(df, params.bbox)
        print(f"[INFO] BBOX removed: {before - len(df)}")

    if params.dedup:
        before = len(df)
        df = df.sort_values(["icao24", "fetch_time_epoch"]).drop_duplicates(["icao24", "fetch_time_epoch"], keep="last")
        print(f"[INFO] Dedup removed: {before - len(df)}")

    tr = Transformer.from_crs("EPSG:4326", "EPSG:5254", always_xy=True)
    x, y = tr.transform(df["lon"].to_numpy(), df["lat"].to_numpy())
    df["x_tm30"] = x
    df["y_tm30"] = y

    write_table(df, out_csv, export_xlsx=params.export_xlsx)
    print("[INFO] Merged CSV:", out_csv.resolve(), "raw:", raw_n, "final:", len(df))
    return out_csv


def build_tracks(df: pd.DataFrame, min_points: int) -> gpd.GeoDataFrame:
    tracks = []
    for icao, g in df.groupby("icao24"):
        g = g.sort_values("fetch_time_epoch")
        if len(g) < min_points:
            continue
        coords = list(zip(g["x_tm30"].to_numpy(), g["y_tm30"].to_numpy()))
        coords2 = [coords[0]]
        for c in coords[1:]:
            if c != coords2[-1]:
                coords2.append(c)
        if len(coords2) < 2:
            continue
        tracks.append({"icao24": icao, "n_points": int(len(g)), "geometry": LineString(coords2)})
    return gpd.GeoDataFrame(tracks, geometry="geometry", crs="EPSG:5254")


def simplify_tracks(gdf: gpd.GeoDataFrame, epsilon_m: float) -> gpd.GeoDataFrame:
    gdf = gdf.copy()
    if epsilon_m and epsilon_m > 0:
        gdf["geometry"] = gdf.geometry.simplify(epsilon_m, preserve_topology=False)
    return gdf


def _grid_spec(points_xy: np.ndarray, pixel_m: float, pad_m: float):
    xs = points_xy[:, 0]
    ys = points_xy[:, 1]
    xmin, xmax = xs.min() - pad_m, xs.max() + pad_m
    ymin, ymax = ys.min() - pad_m, ys.max() + pad_m
    width = int(np.ceil((xmax - xmin) / pixel_m))
    height = int(np.ceil((ymax - ymin) / pixel_m))
    transform = from_origin(xmin, ymax, pixel_m, pixel_m)
    return width, height, transform


def write_geotiff(path: Path, array2d: np.ndarray, transform, dtype, crs, nodata=None):
    path.parent.mkdir(parents=True, exist_ok=True)
    with rasterio.open(
        path,
        "w",
        driver="GTiff",
        height=array2d.shape[0],
        width=array2d.shape[1],
        count=1,
        dtype=dtype,
        crs=crs,
        transform=transform,
        compress="LZW",
        nodata=nodata,
    ) as dst:
        dst.write(array2d, 1)


def compute_slope_from_dem_deg(dem_path: Path, out_slope_tif: Path) -> Path:
    """
    Compute slope (degrees) from DEM using numpy gradients.
    Output grid matches DEM (transform/crs/shape). Nodata preserved as nodata.
    """
    out_slope_tif.parent.mkdir(parents=True, exist_ok=True)

    with rasterio.open(dem_path) as ds:
        dem = ds.read(1).astype("float32")
        transform = ds.transform
        crs = ds.crs
        nodata = ds.nodata
        profile = ds.profile.copy()

    if nodata is not None:
        dem = np.where(dem == nodata, np.nan, dem)

    # cellsize (meters in TM30)
    dx = abs(transform.a)
    dy = abs(transform.e)

    # gradients: axis0 = rows (y), axis1 = cols (x)
    dz_dy, dz_dx = np.gradient(dem, dy, dx)

    slope_rad = np.arctan(np.sqrt(dz_dx ** 2 + dz_dy ** 2))
    slope_deg = np.degrees(slope_rad).astype("float32")

    out_nodata = -9999.0
    slope_deg = np.where(np.isfinite(slope_deg), slope_deg, out_nodata).astype("float32")

    profile.update(driver="GTiff", dtype="float32", count=1, nodata=out_nodata, compress="deflate")

    with rasterio.open(out_slope_tif, "w", **profile) as dst:
        dst.write(slope_deg, 1)

    return out_slope_tif


def prepare_kde_inputs(df: pd.DataFrame, params: Params) -> Tuple[np.ndarray, Optional[np.ndarray]]:
    """
    Prepare inputs for KDE to reduce bias.

    Modes:
      - per_point: every point equal (current behavior)
      - per_aircraft: each aircraft contributes equal total weight (sum weights per icao24 ~= 1)

    Returns:
      pts_fit: (N,2) xy used to fit KDE
      w_fit:   (N,) weights, or None
    """
    rng = np.random.default_rng(42)

    if params.kde_weight_mode == "per_point":
        pts = df[["x_tm30", "y_tm30"]].to_numpy(dtype=float)
        if len(pts) > params.sample_max:
            idx = rng.choice(len(pts), size=params.sample_max, replace=False)
            pts = pts[idx]
        return pts, None

    if params.kde_weight_mode != "per_aircraft":
        raise ValueError(f"Unknown kde_weight_mode={params.kde_weight_mode}")

    groups = []
    weights = []
    for icao, g in df.groupby("icao24"):
        g = g.dropna(subset=["x_tm30", "y_tm30"])
        if g.empty:
            continue

        if len(g) > params.per_aircraft_cap:
            g = g.sample(n=params.per_aircraft_cap, random_state=42)

        pts_g = g[["x_tm30", "y_tm30"]].to_numpy(dtype=float)
        # each aircraft total weight ~= 1
        w_g = np.full(len(pts_g), 1.0 / max(len(pts_g), 1), dtype=float)

        groups.append(pts_g)
        weights.append(w_g)

    if not groups:
        raise SystemExit("[ERROR] KDE için yeterli nokta yok (prepare_kde_inputs).")

    pts = np.vstack(groups)
    w = np.concatenate(weights)

    if len(pts) > params.sample_max:
        idx = rng.choice(len(pts), size=params.sample_max, replace=False)
        pts = pts[idx]
        w = w[idx]

    w = w / w.sum()
    return pts, w


def compute_target_height_weights(df: pd.DataFrame, target_heights: List[float], mode: str = "auto", manual: Optional[List[float]] = None) -> Dict[int, float]:
    """Compute weights for aggregating metrics across multiple TARGET_HEIGHTs.

    - mode="auto": use altitude distribution (geoaltitude/baroaltitude) to weight closest target height.
    - mode="equal": uniform weights.
    - manual: optional explicit weights aligned with target_heights (will be normalized).
    """
    ths = [int(x) for x in target_heights]
    if manual is not None and len(manual) == len(ths):
        w = np.array([float(x) for x in manual], dtype=float)
        w = np.where(np.isfinite(w) & (w > 0), w, 0.0)
        if w.sum() > 0:
            w = w / w.sum()
            return {ths[i]: float(w[i]) for i in range(len(ths))}

    if mode != "auto":
        # Equal weights fallback.
        w = 1.0 / max(len(ths), 1)
        return {t: float(w) for t in ths}

    # Derive automatic weights from altitude distribution when available.
    alt_col = None
    for c in ["geoaltitude", "baroaltitude", "altitude", "geo_altitude", "baro_altitude"]:
        if c in df.columns:
            alt_col = c
            break
    if alt_col is None:
        w = 1.0 / max(len(ths), 1)
        return {t: float(w) for t in ths}

    alts = pd.to_numeric(df[alt_col], errors="coerce").to_numpy(dtype=float)
    alts = alts[np.isfinite(alts)]
    if alts.size < 50:
        w = 1.0 / max(len(ths), 1)
        return {t: float(w) for t in ths}

    # Assign each altitude to the nearest target height.
    th_arr = np.array(ths, dtype=float)
    idx = np.argmin(np.abs(alts[:, None] - th_arr[None, :]), axis=1)
    counts = np.bincount(idx, minlength=len(ths)).astype(float)
    if counts.sum() == 0:
        w = 1.0 / max(len(ths), 1)
        return {t: float(w) for t in ths}
    counts = counts / counts.sum()
    return {ths[i]: float(counts[i]) for i in range(len(ths))}


def sample_raster_values(arr: np.ndarray, transform: Affine, xs: np.ndarray, ys: np.ndarray, nodata: float = 0.0) -> np.ndarray:
    """Sample raster array at world coordinates (xs, ys). Out-of-bounds -> nodata."""
    cols, rows = (~transform) * (xs, ys)
    cols = np.floor(cols).astype(int)
    rows = np.floor(rows).astype(int)
    out = np.full(xs.shape, nodata, dtype=float)
    h, w = arr.shape
    m = (cols >= 0) & (cols < w) & (rows >= 0) & (rows < h)
    out[m] = arr[rows[m], cols[m]].astype(float)
    return out

def make_kde_raster(
    points_xy: np.ndarray,
    out_tif: Path,
    pixel_m: float,
    pad_m: float,
    bandwidth_m: float,
    sample_max: int,
    weights: Optional[np.ndarray] = None,
):
    """Create a KDE raster on the point-extent grid."""
    rng = np.random.default_rng(42)
    pts_fit = points_xy
    w_fit = weights

    if len(pts_fit) > sample_max:
        idx = rng.choice(len(pts_fit), size=sample_max, replace=False)
        pts_fit = pts_fit[idx]
        if w_fit is not None:
            w_fit = w_fit[idx]

    width, height, transform = _grid_spec(points_xy, pixel_m, pad_m)
    xs = transform.c + (np.arange(width) + 0.5) * transform.a
    ys = transform.f + (np.arange(height) + 0.5) * transform.e
    xx, yy = np.meshgrid(xs, ys)
    grid_xy = np.column_stack([xx.ravel(), yy.ravel()])

    kde = KernelDensity(kernel="gaussian", bandwidth=float(bandwidth_m), algorithm="ball_tree")

    if w_fit is None:
        kde.fit(pts_fit)
    else:
        try:
            kde.fit(pts_fit, sample_weight=w_fit)
        except TypeError:
            print("[WARN] KernelDensity.fit sample_weight desteklemiyor; weights yok sayıldı. (Fallback)")
            kde.fit(pts_fit)

    log_d = kde.score_samples(grid_xy)
    d = np.exp(log_d).reshape((height, width)).astype(np.float32)

    write_geotiff(out_tif, d, transform, np.float32, "EPSG:5254", nodata=0.0)
    return out_tif


def tracks_and_kde(in_csv: Path, out_tracks_gpkg: Path, out_kde_tif: Path, params: Params) -> Path:
    df = pd.read_csv(in_csv)
    gdf_tracks = build_tracks(df, min_points=params.min_points)
    gdf_tracks = simplify_tracks(gdf_tracks, epsilon_m=params.epsilon_m)
    out_tracks_gpkg.parent.mkdir(parents=True, exist_ok=True)
    gdf_tracks.to_file(out_tracks_gpkg, layer="tracks_simpl", driver="GPKG")
    print("[INFO] Tracks:", out_tracks_gpkg.resolve(), "(layer=tracks_simpl)")

    pts_fit, w_fit = prepare_kde_inputs(df, params)
    make_kde_raster(
        pts_fit,
        out_kde_tif,
        params.pixel_m,
        params.pad_m,
        params.bandwidth_m,
        params.sample_max,
        weights=w_fit,
    )
    print("[INFO] KDE raster:", out_kde_tif.resolve())
    return out_kde_tif


def hotspot_from_kde(kde_path: Path, out_gpkg: Path, p: float):
    with rasterio.open(kde_path) as src:
        arr = src.read(1).astype("float64")
        transform = src.transform
        crs = src.crs
        nodata = src.nodata

    valid = np.isfinite(arr) & ((arr != nodata) if nodata is not None else True)
    vals = arr[valid]
    vals = vals[vals > 0]
    if vals.size == 0:
        raise SystemExit("[ERROR] KDE positive değer yok.")

    thr = float(np.percentile(vals, p))
    mask = (arr >= thr) & valid

    geoms = []
    for geom, val in shapes(mask.astype("uint8"), mask=mask, transform=transform):
        if val == 1:
            geoms.append(shape(geom))

    gdf = gpd.GeoDataFrame({"p": [p] * len(geoms)}, geometry=geoms, crs=crs)
    if len(gdf) == 0:
        raise SystemExit(f"[ERROR] Hotspot polygon üretilemedi (p={p}).")
    gdf = gdf.dissolve()

    out_gpkg.parent.mkdir(parents=True, exist_ok=True)
    gdf.to_file(out_gpkg, layer="hotspot", driver="GPKG")
    print("[INFO] Hotspot:", out_gpkg.resolve(), "(layer=hotspot)")
    return out_gpkg


def run_viewshed_qgis(
    dem: Path,
    out: Path,
    observer_x: float,
    observer_y: float,
    max_distance: float,
    observer_height: float,
    target_height: float,
    qgis_process: Path,
    o4w_env_bat: Path,
):
    out.parent.mkdir(parents=True, exist_ok=True)

    observer = f"{observer_x},{observer_y}"

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    bat_path = out.parent / f"_run_viewshed_{stamp}.bat"

    bat = f"""@echo off
call "{o4w_env_bat}"
"{qgis_process}" run gdal:viewshed ^
  --INPUT="{str(dem.resolve())}" ^
  --BAND=1 ^
  --OBSERVER={observer} ^
  --OBSERVER_HEIGHT={observer_height} ^
  --TARGET_HEIGHT={target_height} ^
  --MAX_DISTANCE={max_distance} ^
  --VISIBLE_VAL=1 ^
  --INVISIBLE_VAL=0 ^
  --OUT_OF_RANGE_VAL=0 ^
  --NO_DATA_VAL=0 ^
  --OUTPUT="{str(out.resolve())}"
exit /b %ERRORLEVEL%
"""
    bat_path.write_text(bat, encoding="utf-8")
    p = subprocess.run(["cmd.exe", "/d", "/c", str(bat_path)], capture_output=True)
    if p.returncode != 0:
        raise RuntimeError(
            f"[ERROR] viewshed failed\nBAT: {bat_path}\nSTDOUT:\n{_safe_decode(p.stdout)}\nSTDERR:\n{_safe_decode(p.stderr)}"
        )


def _dem_sig(dem_path: Path) -> str:
    """Small signature to separate caches when DEM changes."""
    try:
        st = dem_path.stat()
        return f"{int(st.st_size)}_{int(st.st_mtime)}"
    except Exception:
        return "unknown"

def _viewshed_cache_name(prefix: str, cand_id: int, th_m: int, observer_h: float, max_dist: float, dem_sig: str) -> str:
    oh = f"{observer_h:.1f}".replace(".", "p")
    md = int(round(max_dist))
    return f"{prefix}_cand{cand_id:05d}_th{th_m}m_oh{oh}_md{md}_{dem_sig}.tif"

def prune_viewshed_cache(viewshed_dir: Path, keep_tokens: List[str], prefixes: Tuple[str, ...] = ("cov_", "jam_"), dry_run: bool = False) -> int:
    """Delete cached viewshed rasters outside the current run signature."""
    if not viewshed_dir.exists():
        return 0

    deleted = 0
    for p in viewshed_dir.glob("*.tif"):
        name = p.name
        if not name.startswith(prefixes):
            continue
        if any(tok in name for tok in keep_tokens):
            continue
        try:
            if dry_run:
                print(f"[DRYRUN] Would delete cache: {p}")
            else:
                p.unlink()
            deleted += 1
        except Exception as e:
            print(f"[WARN] Could not delete {p}: {e}")
    return deleted


def _is_valid_raster(path: Path) -> bool:
    """Basic sanity: exists and size>0."""
    try:
        return path.exists() and path.stat().st_size > 1024  # >1KB
    except Exception:
        return False


def align_binary_mask(raster_path: Path, ref_profile) -> np.ndarray:
    with rasterio.open(raster_path) as src:
        arr = src.read(1).astype("float32")
        nodata = src.nodata
        if nodata is not None:
            arr = np.where(arr == nodata, np.nan, arr)
        dst = np.zeros((ref_profile["height"], ref_profile["width"]), dtype="float32")
        reproject(
            source=arr,
            destination=dst,
            src_transform=src.transform,
            src_crs=src.crs,
            dst_transform=ref_profile["transform"],
            dst_crs=ref_profile["crs"],
            resampling=Resampling.nearest,
        )
    return np.isfinite(dst) & (dst > 0)


def generate_candidates(dem_path: Path, aoi_path: Path, aoi_layer: str, out_gpkg: Path, grid_m: float, top_quantile: float, max_candidates: int, cand_sampling_mode: str = "stratified", cand_bins: int = 5, slope_path: Optional[Path] = None, slope_max_pct: float = 15.0):
    with rasterio.open(dem_path) as ds:
        dem = ds.read(1).astype("float32")
        crs = ds.crs
        transform = ds.transform
        nodata = ds.nodata
        h, w = dem.shape
        resx = abs(transform.a)
        resy = abs(transform.e)

    if nodata is not None:
        dem = np.where(dem == nodata, np.nan, dem)

    aoi_union = read_aoi_union(aoi_path, aoi_layer, crs)
    aoi_mask = mask_from_geom(aoi_union, (h, w), transform, all_touched=False)
    valid = aoi_mask & np.isfinite(dem)

    # Apply optional slope mask; percent threshold is converted to degrees.
    if slope_path is not None:
        with rasterio.open(slope_path) as ss:
            slope = ss.read(1).astype("float32")
            slope_nodata = ss.nodata
            slope_crs = ss.crs
            slope_transform = ss.transform
            slope_h, slope_w = slope.shape

        if slope_nodata is not None:
            slope = np.where(slope == slope_nodata, np.nan, slope)

        # Align slope raster to the DEM grid when required.
        if slope_crs != crs or slope_transform != transform or slope_h != h or slope_w != w:
            dst = np.full((h, w), np.nan, dtype="float32")
            from rasterio.warp import reproject
            reproject(
                source=slope,
                destination=dst,
                src_transform=slope_transform,
                src_crs=slope_crs,
                dst_transform=transform,
                dst_crs=crs,
                resampling=Resampling.bilinear,
                src_nodata=np.nan,
                dst_nodata=np.nan,
            )
            slope = dst

        slope_max_deg = float(np.degrees(np.arctan(float(slope_max_pct) / 100.0)))
        valid = valid & np.isfinite(slope) & (slope <= slope_max_deg)
    if valid.sum() == 0:
        raise SystemExit("[ERROR] AOI içinde geçerli DEM yok.")

    thr = float(np.nanquantile(dem[valid], top_quantile))
    high = valid & (dem >= thr)

    step_x = max(1, int(round(grid_m / resx)))
    step_y = max(1, int(round(grid_m / resy)))

    pts, zs = [], []
    for r in range(0, h, step_y):
        for c in range(0, w, step_x):
            if not high[r, c]:
                continue
            x, y = rasterio.transform.xy(transform, r, c, offset="center")
            pts.append(Point(x, y))
            zs.append(float(dem[r, c]))

    # Select candidates by elevation ranking or stratified elevation sampling.
    rng = np.random.default_rng(42)
    zs_arr = np.asarray(zs, dtype=float)
    n_all = len(zs_arr)
    if n_all > max_candidates:
        mode = (cand_sampling_mode or "stratified").lower().strip()
        if mode == "top":
            idx = np.argsort(zs_arr)[::-1][:max_candidates]
        else:
            # stratified: sample roughly equal counts from elevation bins between threshold and max
            bins = int(max(2, cand_bins))
            z_min = float(np.nanmin(zs_arr))
            z_max = float(np.nanmax(zs_arr))
            # Use elevation ranking if bins are degenerate.
            if not np.isfinite(z_min) or not np.isfinite(z_max) or abs(z_max - z_min) < 1e-6:
                idx = np.argsort(zs_arr)[::-1][:max_candidates]
            else:
                edges = np.linspace(z_min, z_max, bins + 1)
                bin_id = np.digitize(zs_arr, edges[1:-1], right=False)  # 0..bins-1
                per_bin = int(np.ceil(max_candidates / bins))
                chosen = []
                for b in range(bins):
                    ids = np.where(bin_id == b)[0]
                    if len(ids) == 0:
                        continue
                    take = min(per_bin, len(ids))
                    chosen.extend(rng.choice(ids, size=take, replace=False).tolist())
                chosen = list(dict.fromkeys(chosen))  # unique, preserve order
                if len(chosen) > max_candidates:
                    chosen = chosen[:max_candidates]
                # Fill remaining with highest elevation not yet chosen
                if len(chosen) < max_candidates:
                    remaining = np.setdiff1d(np.arange(n_all), np.array(chosen, dtype=int), assume_unique=False)
                    rem_sorted = remaining[np.argsort(zs_arr[remaining])[::-1]]
                    need = max_candidates - len(chosen)
                    chosen.extend(rem_sorted[:need].tolist())
                idx = np.array(chosen[:max_candidates], dtype=int)

        pts = [pts[i] for i in idx]
        zs = [float(zs_arr[i]) for i in idx]
    else:
        # Preserve raster scan order.
        pts = pts
        zs = [float(v) for v in zs_arr]

    gdf = gpd.GeoDataFrame({"cand_id": list(range(1, len(pts) + 1)), "z_dem": zs}, geometry=pts, crs=crs)
    out_gpkg.parent.mkdir(parents=True, exist_ok=True)
    gdf.to_file(out_gpkg, layer="candidates", driver="GPKG")

    print("[INFO] DEM res:", resx, resy, "grid_step(px):", step_x, step_y)
    print("[INFO] DEM quantile threshold (z):", thr)
    print("[INFO] Candidates written:", out_gpkg.resolve())
    print("[INFO] Candidate count:", len(gdf))
    return out_gpkg


def score_candidates(
    kde_path: Path,
    aoi_path: Path,
    aoi_layer: str,
    candidates_gpkg: Path,
    params: Params,
    qgis_process: Path,
    o4w_env_bat: Path,
    dem_tm30: Path,
    out_csv: Path,
    viewshed_dir: Path,
    th_weights: Optional[Dict[int, float]] = None,
) -> Path:
    with rasterio.open(kde_path) as src:
        kde = src.read(1).astype("float64")
        ref_profile = src.profile
        transform = src.transform
        crs = src.crs
        nodata = src.nodata
        out_shape = kde.shape
        pixel_area_m2 = abs(transform.a * transform.e)

    aoi_union = read_aoi_union(aoi_path, aoi_layer, crs)
    aoi_mask = mask_from_geom(aoi_union, out_shape, transform, all_touched=False)
    # Evaluation mask combines AOI and valid KDE cells.
    kde_valid = np.isfinite(kde) & ((kde != nodata) if nodata is not None else True)
    eval_mask = aoi_mask & kde_valid

    total_mass = kde_mass(kde, eval_mask, nodata)[0]
    aoi_area_m2 = eval_mask.sum() * pixel_area_m2

    # OMNI mode uses a single distance-decay grid.
    J_omni = None
    if params.ew_mode == "OMNI":
        dist = _make_distance_grid(transform, ref_profile["width"], ref_profile["height"], params.jam_x, params.jam_y)
        J_omni = _ew_jam_factor_omni_linear(dist, params.omni_r_km, params.omni_alpha)
        J_omni = np.where(eval_mask, J_omni, 0.0).astype("float32")

    # Target-height aggregation weights
    if th_weights is None:
        # Default command name.: equal weights
        th_w = {int(t): 1.0 for t in (params.target_heights or [])}
    else:
        th_w = {int(k): float(v) for k, v in th_weights.items()}
    ths = [int(x) for x in params.target_heights]
    w_th = np.array([th_w.get(int(t), 1.0) for t in ths], dtype=float)
    w_th = w_th / w_th.sum()

    # Pre-rank candidates by KDE value and evaluate the top N.
    gdf_all = gpd.read_file(candidates_gpkg, layer="candidates").to_crs(crs).copy()
    if len(gdf_all) == 0:
        raise SystemExit("[ERROR] Aday nokta bulunamadı (candidates layer boş).")

    xs = gdf_all.geometry.x.to_numpy(dtype=float)
    ys = gdf_all.geometry.y.to_numpy(dtype=float)
    kde_pt = sample_raster_values(kde, transform, xs, ys, nodata=0.0)
    gdf_all["kde_pt"] = kde_pt

    max_eval = len(gdf_all)
    req_eval = int(getattr(params, "N", max_eval) or max_eval)
    N_eval = max(1, min(req_eval, max_eval))
    print(f"[INFO] Evaluating top {N_eval} candidate(s) by KDE pre-rank (max available: {max_eval})")
    gdf = gdf_all.sort_values("kde_pt", ascending=False).head(N_eval).copy()
    viewshed_dir.mkdir(parents=True, exist_ok=True)

    ths = [int(x) for x in params.target_heights]
    rows = []

    for i, r in enumerate(gdf.itertuples(index=False), start=1):
        cand_id = int(r.cand_id)
        x = float(r.geometry.x)
        y = float(r.geometry.y)
        z_dem = float(r.z_dem)

        ct_list, cp_list, pb_list, ctew_list = [], [], [], []
        ct_by_th, cp_by_th, pb_by_th = {}, {}, {}
        err = ""

        for th in params.target_heights:
            th_i = int(th)
            cov_tif = viewshed_dir / _viewshed_cache_name("cov", cand_id, th_i, params.observer_height, params.max_distance, _dem_sig(dem_tm30))
            try:
                if params.force_viewshed_recompute or (not _is_valid_raster(cov_tif)):
                    run_viewshed_qgis(
                        dem=dem_tm30,
                        out=cov_tif,
                        observer_x=x,
                        observer_y=y,
                        max_distance=params.max_distance,
                        observer_height=params.observer_height,
                        target_height=float(th),
                        qgis_process=qgis_process,
                        o4w_env_bat=o4w_env_bat,
                    )

                cov = align_binary_mask(cov_tif, ref_profile)
                if VIEWSHED_KEEP_MODE == 'none':
                    try: cov_tif.unlink()
                    except Exception: pass
                covered = eval_mask & cov

                covered_mass = kde_mass(kde, covered, nodata)[0]
                Ct = (covered_mass / total_mass) if total_mass > 0 else 0.0

                # EW-adjusted traffic coverage metric.
                CtEW = np.nan
                if params.ew_mode == "OMNI" and J_omni is not None:
                    eff = cov.astype("float32") * (1.0 - J_omni)
                    covered_mass_ew = kde_mass_weighted(kde, eff, eval_mask, nodata)[0]
                    CtEW = (covered_mass_ew / total_mass) if total_mass > 0 else 0.0
                elif params.ew_mode == "TERRAIN_LOS":
                    dist = _make_distance_grid(transform, ref_profile["width"], ref_profile["height"], params.jam_x, params.jam_y)
                    jam_vs_tif = viewshed_dir / _viewshed_cache_name("jam", 0, int(th), params.jam_height, params.max_distance, _dem_sig(dem_tm30))
                    if params.force_viewshed_recompute or (not _is_valid_raster(jam_vs_tif)):
                        run_viewshed_qgis(
                            dem=dem_tm30,
                            out=jam_vs_tif,
                            observer_x=params.jam_x,
                            observer_y=params.jam_y,
                            max_distance=params.max_distance,
                            observer_height=params.jam_height,
                            target_height=float(th),
                            qgis_process=qgis_process,
                            o4w_env_bat=o4w_env_bat,
                        )
                    jam_los = align_binary_mask(jam_vs_tif, ref_profile)
                    if VIEWSHED_KEEP_MODE == 'none':
                        try: jam_vs_tif.unlink()
                        except Exception: pass
                    jam_los = (jam_los & eval_mask).astype(np.uint8)
                    J_base = _ew_jam_factor_base(dist, th, j0=params.j0, d_decay=params.d_decay, h_decay=params.h_decay, hard_cut=params.hard_cut)
                    J_masked = (J_base * jam_los.astype("float32"))
                    J_masked = np.where(eval_mask, J_masked, 0.0).astype("float32")
                    eff = cov.astype("float32") * (1.0 - J_masked)
                    covered_mass_ew = kde_mass_weighted(kde, eff, eval_mask, nodata)[0]
                    CtEW = (covered_mass_ew / total_mass) if total_mass > 0 else 0.0

                covered_area_m2 = covered.sum() * pixel_area_m2
                Cp = (covered_area_m2 / aoi_area_m2) if aoi_area_m2 > 0 else 0.0
                Pb = 1.0 - Cp

                ct_list.append(Ct)
                cp_list.append(Cp)
                pb_list.append(Pb)
                if np.isfinite(CtEW):
                    ctew_list.append(CtEW)
                ct_by_th[f"Ct_{th_i}m"] = Ct
                ct_by_th[f"CtEW_{th_i}m"] = CtEW
                cp_by_th[f"Cp_{th_i}m"] = Cp
                pb_by_th[f"Pb_{th_i}m"] = Pb

            except Exception as e:
                err = str(e)
                break

        if err or len(ct_list) == 0:
            rec = {"cand_id": cand_id, "x": x, "y": y, "z_dem": z_dem, "Ct": np.nan, "CtEW": np.nan, "Cp": np.nan, "Pb": np.nan, "S": np.nan, "S_baseline": np.nan, "err": err}
            rec.update({f"Ct_{t}m": np.nan for t in ths})
            rec.update({f"CtEW_{t}m": np.nan for t in ths})
            rec.update({f"Cp_{t}m": np.nan for t in ths})
            rec.update({f"Pb_{t}m": np.nan for t in ths})
            rows.append(rec)
        else:
            ct_arr = np.array(ct_list, dtype=float)
            cp_arr = np.array(cp_list, dtype=float)
            pb_arr = np.array(pb_list, dtype=float)
            Ct_avg = float(np.average(ct_arr, weights=w_th))
            Cp_avg = float(np.average(cp_arr, weights=w_th))
            Pb_avg = float(np.average(pb_arr, weights=w_th))
            CtEW_avg = float(np.average(np.array(ctew_list, dtype=float), weights=w_th)) if len(ctew_list) == len(w_th) else np.nan

            # Baseline and final score.
            S_baseline = 0.5 * Ct_avg - 0.2 * Pb_avg
            if params.ew_mode == "OFF":
                S = S_baseline
            else:
                S = 0.5 * Ct_avg + 0.3 * (CtEW_avg if np.isfinite(CtEW_avg) else 0.0) - 0.2 * Pb_avg

            rec = {"cand_id": cand_id, "x": x, "y": y, "z_dem": z_dem, "Ct": Ct_avg, "CtEW": CtEW_avg, "Cp": Cp_avg, "Pb": Pb_avg, "S": S, "S_baseline": S_baseline, "err": ""}
            rec.update(ct_by_th)
            rec.update(cp_by_th)
            rec.update(pb_by_th)
            rows.append(rec)

        if i % 10 == 0:
            print(f"[INFO] processed {i}/{len(gdf)}")

    df = pd.DataFrame(rows)
    out_csv.parent.mkdir(parents=True, exist_ok=True)
    write_table(df, out_csv, export_xlsx=params.export_xlsx)

    sort_col = "S" if ("S" in df.columns) else "S_baseline"
    df_ok = df[df["err"].fillna("") == ""].copy()
    if not df_ok.empty:
        df_ok = df_ok.sort_values(sort_col, ascending=False)
        cols_show = ["cand_id", "x", "y", "z_dem", "Ct", "CtEW", "Cp", "Pb", sort_col]
        cols_show = [c for c in cols_show if c in df_ok.columns]
        preview_n = int(getattr(params, "topk", 5))
        top_preview = df_ok.head(preview_n)[cols_show]
        print(f"\n[TOP {preview_n}]")
        print(top_preview.to_string(index=False))
    else:
        preview_n = int(getattr(params, "topk", 5))
        print(f"\n[TOP {preview_n}]")
        print("No valid candidates. All rows have errors.")
        if "err" in df.columns:
            errs = [str(x) for x in df["err"].dropna().astype(str).unique().tolist() if str(x).strip()]
            if errs:
                print("[ERROR SUMMARY] First unique errors:")
                for msg in errs[:5]:
                    print(" -", msg)

    print("[INFO] CSV written:", out_csv.resolve())

    # --- AŞAMA 1 (Decision Table) post-process (CSV+XLSX + delta_rank coloring) ---
    # Run only when valid scored candidates exist.
    if not df_ok.empty:
        try:
            heights = getattr(params, "target_heights", (1000, 3000, 5000))
            a1_paths = write_a1_tables_from_candidate_scores(
                candidate_scores_csv=out_csv,
                out_dir=out_csv.parent,
                topn=10,
                heights=tuple(heights),
            )
            print("[INFO] A1 tables written:", a1_paths)
        except Exception as e:
            print("[WARN] A1 tables could not be generated:", e)
    else:
        print("[WARN] A1 skipped because there are no valid scored candidates.")
    return out_csv


def export_topk(scores_csv: Path, candidates_gpkg: Path, topk: int, out_gpkg: Path, out_layer: str, out_csv: Path, export_xlsx: bool = True) -> List[int]:
    df = pd.read_csv(scores_csv)
    sort_col = "S" if ("S" in df.columns) else "S_baseline"
    df_ok = df[(df["err"].fillna("") == "")].sort_values(sort_col, ascending=False).head(topk).copy()
    gdf_cand = gpd.read_file(candidates_gpkg, layer="candidates")
    gdf = gdf_cand.merge(df_ok, on="cand_id", how="inner")

    out_gpkg.parent.mkdir(parents=True, exist_ok=True)
        # Overwrite output GPKG to avoid 'Layer already exists' errors
    out_gpkg = Path(out_gpkg)
    if out_gpkg.exists():
        try:
            out_gpkg.unlink()
        except Exception:
            pass
    gdf.to_file(out_gpkg, layer=out_layer, driver="GPKG")
    write_table(df_ok, out_csv, export_xlsx=export_xlsx)

    ids = df_ok["cand_id"].astype(int).tolist()
    print("[INFO] TopK GPKG:", out_gpkg.resolve(), f"(layer={out_layer})")
    print("[INFO] TopK CSV:", out_csv.resolve())
    print("[INFO] TopK cand_id:", ids)
    return ids


# -----------------------------------------------------------------------------
# QGIS visualization outputs
# -----------------------------------------------------------------------------

def _make_distance_grid(transform, width: int, height: int, x0: float, y0: float) -> np.ndarray:
    xs = transform.c + (np.arange(width) + 0.5) * transform.a
    ys = transform.f + (np.arange(height) + 0.5) * transform.e  # e usually negative
    dx2 = (xs - x0).astype("float64") ** 2
    dy2 = (ys - y0).astype("float64") ** 2
    dist = np.sqrt(dy2[:, None] + dx2[None, :]).astype("float32")
    return dist


def _ew_jam_factor_base(dist_m: np.ndarray, th_m: float, j0: float, d_decay: float, h_decay: float, hard_cut: float = 0.0) -> np.ndarray:
    d_decay = max(float(d_decay), 1.0)
    h_decay = max(float(h_decay), 1.0)
    j0 = float(np.clip(j0, 0.0, 1.0))
    J = j0 * np.exp(-dist_m / d_decay) * np.exp(-float(th_m) / h_decay)
    if hard_cut and hard_cut > 0:
        J = np.where(dist_m <= hard_cut, J, 0.0)
    return np.clip(J.astype("float32"), 0.0, 1.0)


def _ew_jam_factor_omni_linear(dist_m: np.ndarray, r_km: float, alpha: float, hard_cut_m: float = 0.0) -> np.ndarray:
    """Compute the OMNI linear distance-decay jammer factor."""
    R = max(float(r_km) * 1000.0, 1.0)
    a = float(alpha)
    a = 0.0 if a < 0 else (1.0 if a > 1 else a)
    J = a * np.maximum(0.0, 1.0 - (dist_m / R))
    if hard_cut_m and hard_cut_m > 0:
        J = np.where(dist_m <= hard_cut_m, J, 0.0)
    return np.clip(J.astype("float32"), 0.0, 1.0)


def create_qgis_vis_layers(
    kde_path: Path,
    aoi_path: Path,
    aoi_layer: str,
    viewshed_dir: Path,
    top_ids: List[int],
    target_heights: List[float],
    vis_root: Path,
    ew_mode: str,
    jam_x: float,
    jam_y: float,
    omni_r_km: float,
    omni_alpha: float,
    jam_height: float,
    j0: float,
    d_decay: float,
    h_decay: float,
    hard_cut: float,
    dem_tm30: Path,
    qgis_process: Path,
    o4w_env_bat: Path,
    observer_height: float,
    force_viewshed_recompute: bool,
    max_distance: float,
):
    """Create QGIS-ready NO_EW, WITH_EW, JAM_FACTOR, and JAM_VIEWSHED rasters."""
    vis_root = Path(vis_root)
    noew_dir = vis_root / "NO_EW"
    withew_dir = vis_root / "WITH_EW"
    jam_dir = vis_root / "JAM_FACTOR"
    jam_vs_dir = vis_root / "JAM_VIEWSHED"   

    noew_dir.mkdir(parents=True, exist_ok=True)
    withew_dir.mkdir(parents=True, exist_ok=True)
    jam_dir.mkdir(parents=True, exist_ok=True)
    jam_vs_dir.mkdir(parents=True, exist_ok=True)

    with rasterio.open(kde_path) as src:
        ref_profile = src.profile
        ref_transform = src.transform
        ref_crs = src.crs
        ref_shape = (src.height, src.width)

    aoi_union = read_aoi_union(aoi_path, aoi_layer, ref_crs)
    aoi_mask = mask_from_geom(aoi_union, ref_shape, ref_transform, all_touched=False)
    # For visualization we treat AOI mask as evaluation mask
    eval_mask = aoi_mask

    ew_mode_u = (ew_mode or "OFF").strip().upper()

    # Distance-to-jammer grid.
    dist = _make_distance_grid(ref_transform, ref_profile["width"], ref_profile["height"], jam_x, jam_y)

    if ew_mode_u == "OFF":
        # Export only baseline visibility layers.
        for cid in top_ids:
            for th in target_heights:
                th_i = int(th)
                src_cov = viewshed_dir / _viewshed_cache_name("cov", cid, th_i, observer_height, max_distance, _dem_sig(dem_tm30))
                if not _is_valid_raster(src_cov):
                    continue
                dst_noew = noew_dir / src_cov.name
                if not dst_noew.exists():
                    shutil.copy2(src_cov, dst_noew)
        print("[INFO] EW_MODE=OFF: only NO_EW layers exported.")
        return

    if ew_mode_u == "OMNI":
        # OMNI jammer factor without terrain masking.
        J = _ew_jam_factor_omni_linear(dist, omni_r_km, omni_alpha)
        J = np.where(aoi_mask, J, 0.0).astype("float32")
        jam_tif = jam_dir / f"jam_factor_omni_r{float(omni_r_km):.1f}km_a{float(omni_alpha):.2f}.tif"
        write_geotiff(jam_tif, J, ref_transform, np.float32, ref_crs, nodata=0.0)
        print("[INFO] OMNI jam factor tif:", jam_tif.resolve())

        # Build EW-adjusted coverage for Top-K candidates.
        for cid in top_ids:
            for th in target_heights:
                th_i = int(th)
                src_cov = viewshed_dir / _viewshed_cache_name("cov", cid, th_i, observer_height, max_distance, _dem_sig(dem_tm30))
                if not _is_valid_raster(src_cov):
                    continue

                dst_noew = noew_dir / src_cov.name
                if not dst_noew.exists():
                    shutil.copy2(src_cov, dst_noew)

                cov = align_binary_mask(src_cov, ref_profile).astype("float32")
                ew = cov * (1.0 - J)
                ew = np.where(aoi_mask, ew, 0.0).astype("float32")
                dst_withew = withew_dir / f"ew_{src_cov.stem}_omni.tif"
                write_geotiff(dst_withew, ew, ref_transform, np.float32, ref_crs, nodata=0.0)

        print("[INFO] EW_MODE=OMNI: WITH_EW layers exported.")
        return

    # TERRAIN_LOS uses the terrain-aware workflow below.

    # Jammer LOS mask per target height.
    jam_los_by_th: Dict[int, np.ndarray] = {}
    jam_factor_by_th: Dict[int, np.ndarray] = {}

    for th in target_heights:
        th_i = int(th)

        # Compute jammer viewshed on DEM grid and align to KDE grid.
        jam_vs_tif = jam_vs_dir / _viewshed_cache_name("jam", 0, th_i, jam_height, max_distance, _dem_sig(dem_tm30))
        if force_viewshed_recompute or (not _is_valid_raster(jam_vs_tif)):
            run_viewshed_qgis(
                dem=dem_tm30,
                out=jam_vs_tif,
                observer_x=jam_x,
                observer_y=jam_y,
                max_distance=max_distance,      # Uses max_distance.
                observer_height=jam_height,     # Jammer height.
                target_height=float(th),        # Target height used for coverage.
                qgis_process=qgis_process,
                o4w_env_bat=o4w_env_bat,
            )

        jam_los = align_binary_mask(jam_vs_tif, ref_profile)
        jam_los = (jam_los & eval_mask).astype(np.uint8)  # 0/1
        jam_los_by_th[th_i] = jam_los

        # Distance- and height-decayed jammer factor masked by LOS.
        J_base = _ew_jam_factor_base(dist, th, j0=j0, d_decay=d_decay, h_decay=h_decay, hard_cut=hard_cut)
        J_masked = (J_base * jam_los.astype("float32"))
        J_masked = np.where(eval_mask, J_masked, 0.0).astype("float32")

        jam_factor_by_th[th_i] = J_masked

        jam_tif = jam_dir / f"jam_factor_th{th_i}m_j0{j0:.2f}_dd{int(d_decay)}_hd{int(h_decay)}_md{int(max_distance)}.tif"
        write_geotiff(jam_tif, J_masked, ref_transform, np.float32, ref_crs, nodata=0.0)
        print("[INFO] Jam factor tif (LOS-masked):", jam_tif.resolve())

    # Build EW-adjusted coverage for Top-K candidates.
    for cid in top_ids:
        for th in target_heights:
            th_i = int(th)
            src_cov = viewshed_dir / _viewshed_cache_name("cov", cid, th_i, observer_height, max_distance, _dem_sig(dem_tm30))
            if not _is_valid_raster(src_cov):
                print("[WARN] Missing viewshed:", src_cov)
                continue

            dst_noew = noew_dir / src_cov.name
            if not dst_noew.exists():
                shutil.copy2(src_cov, dst_noew)

            cov_mask = align_binary_mask(src_cov, ref_profile)
            cov_base = cov_mask.astype("float32")

            J = jam_factor_by_th[th_i]
            vis = (1.0 - J).astype("float32")

            cov_ew = cov_base * vis
            cov_ew = np.where(aoi_mask, cov_ew, 0.0).astype("float32")

            out_ew = withew_dir / f"cov_cand{cid:05d}_th{th_i}m_EW_real.tif"
            write_geotiff(out_ew, cov_ew, ref_transform, np.float32, ref_crs, nodata=0.0)
            print("[INFO] EW coverage tif:", out_ew.resolve())

    readme = vis_root / "README_QGIS_VIS.txt"
    readme.write_text(
        "\n".join(
            [
                "QGIS VIS OUTPUT (REALISTIC EW + TERRAIN-AWARE JAMMER LOS)",
                f"KDE grid reference: {kde_path.resolve()}",
                f"Viewshed dir: {viewshed_dir.resolve()}",
                f"Top IDs: {top_ids}",
                f"Target heights: {target_heights}",
                "",
                "EW model (LOS-masked):",
                "  J_base(d,h) = j0 * exp(-d/d_decay) * exp(-h/h_decay)",
                "  jam_LOS(th) computed by gdal:viewshed from jammer (observer=jammer, target_height=th)",
                "  J = J_base * jam_LOS",
                "  EW coverage = base_coverage * (1 - J)",
                "",
                f"Jammer x,y: {jam_x}, {jam_y}",
                f"jam_height={jam_height} m",
                f"j0={j0}  d_decay={d_decay}  h_decay={h_decay}  hard_cut={hard_cut}",
                f"max_distance (used for radar+jammer) = {max_distance} m",
                "",
                "Load in QGIS:",
                "- rasters/_QGIS_VIS/NO_EW/*.tif  (0/1)",
                "- rasters/_QGIS_VIS/JAM_VIEWSHED/*.tif (0/1)  <-- terrain/LOS mask",
                "- rasters/_QGIS_VIS/JAM_FACTOR/*.tif (0..1)    <-- LOS-masked jammer factor",
                "- rasters/_QGIS_VIS/WITH_EW/*.tif (0..1 float)",
            ]
        ),
        encoding="utf-8",
    )

    print("[INFO] QGIS VIS folder ready:", vis_root.resolve())
    return vis_root


def _safe_copy(src: Path, dst: Path):
    dst.parent.mkdir(parents=True, exist_ok=True)
    if src.exists():
        shutil.copy2(src, dst)

def _safe_copytree(src: Path, dst: Path):
    if not src.exists():
        return
    if dst.exists():
        shutil.rmtree(dst)
    shutil.copytree(src, dst)

def sync_qgis_vis_bundle(
    tree: Dict[str, Path],
    params: Params,
    dem_tm30: Path,
    slope_path: Optional[Path],
    kde_tif: Path,
    hotspot_p95_gpkg: Path,
    tracks_gpkg: Path,
    candidates_gpkg: Path,
    scores_csv: Path,
    top_gpkg: Path,
    top_csv: Path,
) -> Path:
    """Create latest and archived QGIS presentation bundles."""
    qvis_root = tree["qgis_vis"]
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")
    run_dir = qvis_root / "runs" / run_id
    latest_dir = qvis_root / "latest"

    # Create bundle structure.
    for base in [run_dir, latest_dir]:
        for sub in ["layers", "styles", "layouts", "exports"]:
            (base / sub).mkdir(parents=True, exist_ok=True)

    # Copy canonical layers into latest and archive folders.
    mapping = [
        (dem_tm30, "layers/dem_tm30.tif"),
        (kde_tif, "layers/kde_ct.tif"),
        (hotspot_p95_gpkg, "layers/hotspot_p95.gpkg"),
        (tracks_gpkg, "layers/tracks_tm30.gpkg"),
        (candidates_gpkg, "layers/candidates.gpkg"),
        (scores_csv, "layers/candidate_scores.csv"),
        (top_gpkg, "layers/topK_points.gpkg"),
        (top_csv, "layers/topK_points.csv"),
    ]
    if slope_path and slope_path.exists():
        mapping.append((slope_path, "layers/slope_deg.tif"))

    # Include raster visualization products when available.
    vis_root = tree["rasters"] / "_QGIS_VIS"
    vis_dst_rel = "layers/_QGIS_VIS"

    manifest = {
        "run_id": run_id,
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "ew_mode": params.ew_mode,
        "omni_r_km": getattr(params, "omni_r_km", None),
        "omni_alpha": getattr(params, "omni_alpha", None),
        "paths": {},
    }

    def _copy_into(base: Path):
        for src, rel in mapping:
            dst = base / rel
            _safe_copy(src, dst)
            manifest["paths"].setdefault(rel, {})["source"] = str(src)
        # Copy VIS folders into the bundle.
        if vis_root.exists():
            _safe_copytree(vis_root, base / vis_dst_rel)

    _copy_into(run_dir)
    _copy_into(latest_dir)

    # Write manifest
    for base in [run_dir, latest_dir]:
        (base / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")

    return latest_dir


def _add_delta_ratio_columns(df, heights=None):
    """Add delta/ratio columns for baseline Ct/CtEW and altitude-specific Ct_* / CtEW_* pairs if present."""
    if 'Ct' in df.columns and 'CtEW' in df.columns:
        df['delta'] = df['Ct'] - df['CtEW']
        df['ratio'] = (df['CtEW'] / df['Ct']).replace([float('inf'), -float('inf')], float('nan')).clip(lower=0.0, upper=1.0)
    if heights is None:
        heights = []
        for col in df.columns:
            m = re.match(r"^Ct_(\d+)m$", str(col))
            if m and f"CtEW_{m.group(1)}m" in df.columns:
                heights.append(int(m.group(1)))
    for h in sorted(set(int(x) for x in heights)):
        c = f'Ct_{h}m'
        ce = f'CtEW_{h}m'
        if c in df.columns and ce in df.columns:
            df[f'delta_{h}m'] = df[c] - df[ce]
            df[f'ratio_{h}m'] = (df[ce] / df[c]).replace([float('inf'), -float('inf')], float('nan')).clip(lower=0.0, upper=1.0)
    return df

def main():
    root = None
    root = tk.Tk()
    root.withdraw()

    print("RUNNING FILE:", __file__)

    messagebox.showinfo("Radar Site Selection Pipeline", "Pipeline başlayacak. Dosyaları sırayla seç.")

    processed_dir = choose_processed_dir()
    tree = make_output_tree(processed_dir)
    log_fh = None
    orig_stdout = None
    orig_stderr = None

    try:
        log_fh, orig_stdout, orig_stderr = _start_run_logging(tree["processed"] / "log.txt")

        aoi_path, aoi_layer = choose_aoi()
        dem_path = choose_dem()
        qgis_process, o4w_env_bat = choose_qgis_tools()
        states_csvs = choose_states_csvs()
        params = ask_params()

        # Prepare TM30 DEM raster.
        dem_tm30 = ensure_dem_tm30(dem_path, tree["rasters"] / "dem_tm30.tif")

        # Merge and clean ADS-B tables.
        merged_csv = merge_clean_tm30(states_csvs, tree["tables"] / "merged_clean_tm30.csv", params)

        # Compute target-height weights from merged ADS-B altitudes when possible.
        th_weights = None
        try:
            cols0 = pd.read_csv(merged_csv, nrows=0).columns.tolist()
            alt_candidates = ["geo_altitude","baro_altitude","geoaltitude","baroaltitude","geo_alt","baro_alt","altitude","alt"]
            usecols = [c for c in alt_candidates if c in cols0]
            if not usecols:
                raise ValueError("No altitude columns found for auto weighting.")
            df_alt = pd.read_csv(merged_csv, usecols=usecols, low_memory=False)
            th_weights = compute_target_height_weights(df_alt, params.target_heights, mode=params.target_weight_mode, manual=params.target_height_weights)
        except Exception as e:
            print(f"[WARN] Target-height weights auto-compute skipped: {e}")

        # Generate tracks and KDE outputs.
        kde_tif = tracks_and_kde(
            merged_csv,
            out_tracks_gpkg=tree["vectors"] / "tracks_tm30.gpkg",
            out_kde_tif=tree["rasters"] / f"heatmap_kde_tm30_bw{int(params.bandwidth_m)}m.tif",
            params=params,
        )

        # Generate hotspot polygons.
        hotspot_from_kde(kde_tif, tree["vectors"] / f"hotspot_p95_bw{int(params.bandwidth_m)}m.gpkg", params.p95)

        # Generate candidate points.
        candidates_gpkg = tree["vectors"] / f"candidates_grid_{int(params.grid_m)}m_top{int((1-params.top_quantile)*100)}pct.gpkg"

        slope_for_candidates: Optional[Path] = None
        if params.use_slope_mask:
            slope_for_candidates = tree["slope"] / "slope_from_dem_deg.tif"
            if not slope_for_candidates.exists():
                print(f"[INFO] Computing slope from DEM -> {slope_for_candidates}")
                compute_slope_from_dem_deg(dem_tm30, slope_for_candidates)

        generate_candidates(
            dem_tm30,
            aoi_path,
            aoi_layer,
            candidates_gpkg,
            params.grid_m,
            params.top_quantile,
            params.max_candidates,
            cand_sampling_mode=params.cand_sampling_mode,
            cand_bins=params.cand_bins,
            slope_path=slope_for_candidates,
            slope_max_pct=params.slope_max_pct,
        )

        try:
            cand_count = len(gpd.read_file(candidates_gpkg, layer="candidates"))
        except Exception:
            cand_count = 0
        if cand_count <= 0:
            raise SystemExit("[ERROR] Candidate pool boş üretildi.")
        params.N = _ask_int(
            "Aday tarama",
            f"Viewshed ile değerlendirilecek aday sayısı N gir. Maksimum mevcut aday sayısı: {cand_count}",
            min(int(params.N), cand_count) if getattr(params, "N", None) else cand_count,
        )
        params.N = max(1, min(int(params.N), cand_count))
        print(f"[INFO] User-selected evaluation count N = {params.N} (max available: {cand_count})")

        # Score candidates and write viewshed outputs.
        scores_csv = tree["tables"] / "candidate_scores_baseline.csv"
        score_candidates(
            kde_path=kde_tif,
            aoi_path=aoi_path,
            aoi_layer=aoi_layer,
            candidates_gpkg=candidates_gpkg,
            params=params,
            th_weights=th_weights,
            qgis_process=qgis_process,
            o4w_env_bat=o4w_env_bat,
            dem_tm30=dem_tm30,
            out_csv=scores_csv,
            viewshed_dir=tree["viewshed"],
        )

        # TopK -> vectors + tables
        top_gpkg = tree["vectors"] / f"top{params.topk}_points.gpkg"
        top_csv = tree["tables"] / f"top{params.topk}_points.csv"
        top_ids = export_topk(scores_csv, candidates_gpkg, params.topk, top_gpkg, f"top{params.topk}", top_csv, export_xlsx=params.export_xlsx)

        # Export QGIS visualization layers.
        create_qgis_vis_layers(
            kde_path=kde_tif,
            aoi_path=aoi_path,
            aoi_layer=aoi_layer,
            viewshed_dir=tree["viewshed"],
            top_ids=top_ids,
            target_heights=params.target_heights,
            vis_root=tree["qgis_vis"],
            ew_mode=params.ew_mode,
            jam_x=params.jam_x,
            jam_y=params.jam_y,
            omni_r_km=params.omni_r_km,
            omni_alpha=params.omni_alpha,
            jam_height=params.jam_height,
            j0=params.j0,
            d_decay=params.d_decay,
            h_decay=params.h_decay,
            hard_cut=params.hard_cut,
            dem_tm30=dem_tm30,
            qgis_process=qgis_process,
            o4w_env_bat=o4w_env_bat,
            observer_height=params.observer_height,
            force_viewshed_recompute=params.force_viewshed_recompute,
            max_distance=params.max_distance,
        )

        populate_latest_layers(tree, params)
        update_latest_qgis_project_and_exports(tree, params)

        if params.prune_viewshed_cache:
            dem_sig = _dem_sig(dem_tm30)
            md = int(round(params.max_distance))
            oh_cov = f"{params.observer_height:.1f}".replace(".", "p")
            oh_jam = f"{params.jam_height:.1f}".replace(".", "p")
            keep_tokens = [
                f"_oh{oh_cov}_md{md}_{dem_sig}",
                f"_oh{oh_jam}_md{md}_{dem_sig}",
            ]
            deleted = prune_viewshed_cache(tree["viewshed"], keep_tokens=keep_tokens, dry_run=False)
            print(f"[INFO] Cache prune deleted {deleted} file(s).")

        inputs = {
            "aoi_path": str(aoi_path),
            "aoi_layer": aoi_layer,
            "dem_path": str(dem_path),
            "dem_tm30": str(dem_tm30),
            "states_csvs": [str(p) for p in states_csvs],
        }
        outputs = {
            "merged_csv": str(merged_csv),
            "kde_tif": str(kde_tif),
            "hotspot_p95": str(tree["vectors"] / f"hotspot_p95_bw{int(params.bandwidth_m)}m.gpkg"),
            "candidates_gpkg": str(candidates_gpkg),
            "scores_csv": str(scores_csv),
            "top_gpkg": str(top_gpkg),
            "top_csv": str(top_csv),
            "th_weights": th_weights,
        }
        write_run_reports(tree, params, inputs, outputs)

        messagebox.showinfo("Bitti", f"Pipeline tamamlandı.\nÇıktılar: {processed_dir}\nLog: {tree['processed'] / 'log.txt'}")
        print("[DONE] Pipeline complete.")
    finally:
        try:
            if root is not None:
                root.destroy()
        except Exception:
            pass
        if log_fh is not None:
            _stop_run_logging(log_fh, orig_stdout, orig_stderr)


if __name__ == "__main__":
    main()
