# Trend detection and curvilinear regridding for gridded climate data

[**Open the notebook →**](trend_detection_and_regridding.ipynb) (renders on GitHub with all outputs)

| Step | What it checks | Result on the sample data |
|---|---|---|
| Area-weighted global mean SST, Mann–Kendall + Sen's slope | cos(lat) weighting vs naive mean | +0.118 °C/decade (1970–2021); unweighted mean understates by 0.010 °C/decade |
| Pixel-wise trends with `xarray.apply_ufunc` | multiple testing across ~10,800 cells | 78% of cells significant at p<0.05 → 76% after Benjamini–Hochberg FDR |
| Monthly vs annual data | serial correlation inflating significance | 90% significant (plain MK, monthly) → 83% (Yue–Wang) → 74% (annual) |
| Curvilinear RCM grid → regular 1° grid | regridding error, 0/360° seam, extrapolation | round-trip RMSE 0.73 °C, bias ≈ 0 °C |

`climtools.py` holds the functions; `test_climtools.py` checks them against `pymannkendall` and against analytic cases, including a grid that crosses the antimeridian.

```bash
pip install -r requirements.txt
python -m pytest -q          # 6 tests
jupyter notebook trend_detection_and_regridding.ipynb
```

Data: NOAA ERSST v5 and RASM model output, both public, downloaded automatically through `xarray.tutorial`.
