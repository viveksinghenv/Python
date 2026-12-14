# Python for spatial and environmental analysis

**Vivek Singh**, environmental engineer and geospatial scientist (PhD, IIT (ISM) Dhanbad; postdoctoral fellow, Trinity College Dublin, 2024–2026).
I build reproducible Python pipelines for hydrology, climate data and remote sensing: national-scale groundwater recharge datasets, CMIP6 processing, Random Forest groundwater models, and multi-criteria siting of environmental infrastructure. Six SCI-indexed journal articles.

## Notebooks

- [**Trend detection and curvilinear regridding for gridded climate data**](notebooks/climate_trends_regridding/): Mann–Kendall/Sen trends with area weighting, serial-correlation correction and FDR control; sphere-aware regridding of a regional climate model grid with round-trip validation. Helper functions are tested against reference implementations.

Tools I use: xarray, rasterio, GeoPandas, GDAL, xESMF, joblib, scikit-learn, Google Earth Engine, ArcGIS Pro, QGIS, ESA SNAP, PostgreSQL/PostGIS.

## Daily job search (cloud)

`jobsearch/` runs my job crawlers every morning on GitHub Actions, scores new jobs and sends a digest to Telegram. Setup: [jobsearch/SETUP.md](jobsearch/SETUP.md).
