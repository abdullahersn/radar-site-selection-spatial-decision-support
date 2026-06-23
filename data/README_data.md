# Data

This repository does not include raw ADS-B CSV files, DEM rasters, AOI vector data, or generated geospatial outputs because these files may be large and case-study specific.

Expected input data:

1. **ADS-B observations**

   - Expected format: OpenSky Network state-vector CSV files.
   - Required fields include aircraft identifier, longitude, latitude, and timestamp fields used by the preprocessing step.

2. **Digital Elevation Model (DEM)**

   - Expected format: georeferenced GeoTIFF (`.tif`).
   - The thesis case study used an ALOS PALSAR DEM obtained from ASF Vertex.
   - Other DEM sources can be used if the raster has a valid CRS.

3. **Area of Interest (AOI)**

   - Expected format: polygon vector data in GeoPackage (`.gpkg`) or Shapefile (`.shp`) format.

4. **QGIS/OSGeo4W tools**

   - Required for running `gdal:viewshed` through `qgis_process`.
