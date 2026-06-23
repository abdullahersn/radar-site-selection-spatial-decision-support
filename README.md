# Radar Site Selection Spatial Decision Support

This repository contains a single-file Python pipeline for GIS-based radar site assessment using open-source ADS-B observations, DEM-based line-of-sight analysis, KDE-based air traffic density modelling, and jammer-aware robustness evaluation.

## Scope

This is a GIS-based spatial decision support workflow. It is not a full electromagnetic propagation model or an operational radar performance model.

## Main Workflow

- Select AOI polygon.
- Select DEM raster.
- Select QGIS/OSGeo4W tools.
- Select OpenSky state-vector CSV files.
- Merge and clean ADS-B observations.
- Project observations to EPSG:5254.
- Generate tracks and KDE traffic-density raster.
- Generate candidate radar sites.
- Compute viewshed coverage.
- Evaluate baseline and jammer-aware scores.
- Export Top-K candidate points and QGIS visualization layers.

## Required Inputs

- AOI polygon file: `.gpkg` or `.shp`
- DEM raster: `.tif`
- OpenSky state-vector CSV files
- QGIS/OSGeo4W installation with `qgis_process`

## Data Sources and Input Formats

This workflow expects the following input data:

- **ADS-B observations:** OpenSky Network state-vector CSV files. The CSV files should include at least aircraft identifier, longitude, latitude, and timestamp fields required by the preprocessing step.
- **Digital Elevation Model (DEM):** A georeferenced DEM raster in GeoTIFF (`.tif`) format. In the thesis case study, an ALOS PALSAR DEM obtained from ASF Vertex was used, but another georeferenced DEM source may also be used if it has a valid coordinate reference system.
- **Area of Interest (AOI):** A polygon vector layer in GeoPackage (`.gpkg`) or Shapefile (`.shp`) format.
- **QGIS/OSGeo4W tools:** QGIS Processing tools must be available because the pipeline calls `gdal:viewshed` through `qgis_process`.

## Main Outputs

- `tables/merged_clean_tm30.csv`
- `rasters/heatmap_kde_tm30_*.tif`
- `vectors/candidates_*.gpkg`
- `tables/candidate_scores_baseline.csv`
- `vectors/topK_points.gpkg`
- `_QGIS_VIS/NO_EW`
- `_QGIS_VIS/WITH_EW`
- `_QGIS_VIS/JAM_FACTOR`
- `_QGIS_VIS/JAM_VIEWSHED`

## Metrics

- `Ct`: traffic-weighted coverage ratio.
- `CtEW`: jammer-aware traffic-weighted coverage ratio.
- `Cp`: spatial coverage ratio.
- `Pb`: blind-zone ratio.
- `S`: integrated decision score.

## Installation

Install Python dependencies with:

```bash
pip install -r requirements.txt
```

QGIS/OSGeo4W must be installed separately because `gdal:viewshed` is executed through QGIS processing tools.

For conda users, an environment file is also provided:

```bash
conda env create -f environment.yml
conda activate radar-site-selection
```

## Usage

Run the pipeline with:

```bash
python src/radar_site_selection_pipeline.py
```

The script uses a Tkinter-based interactive workflow and prompts the user to select AOI, DEM, QGIS tools, and ADS-B CSV files.

## Data Note

Large input data and generated geospatial outputs are not included in the repository. See `data/README_data.md` and `outputs/README_outputs.md` for expected data and output structure.
