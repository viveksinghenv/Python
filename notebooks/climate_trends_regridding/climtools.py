"""
climtools.py - small, tested helpers for gridded climate data.

    mann_kendall(y, yue_wang=False)  Mann-Kendall trend test + Sen's slope
    sen_slope(y)                     Theil-Sen slope (median of pairwise slopes)
    fdr_bh(p, alpha)                 Benjamini-Hochberg false-discovery-rate mask
    lat_weights(lat)                 cos(latitude) area weights
    regrid_idw(...)                  curvilinear -> regular grid, inverse-distance
                                     weighting on the sphere (KD-tree, no ESMF needed)

All functions work on plain NumPy arrays so they can be wrapped with
xarray.apply_ufunc and checked against reference implementations
(see test_climtools.py, which compares them with pymannkendall).

Author: Vivek Singh
"""

import numpy as np
from scipy import stats
from scipy.spatial import cKDTree


# ---------------------------------------------------------------------------
# Trend detection
# ---------------------------------------------------------------------------
def sen_slope(y):
    """Theil-Sen slope per time step. NaNs are dropped."""
    y = np.asarray(y, dtype=float)
    t = np.arange(y.size)
    ok = ~np.isnan(y)
    y, t = y[ok], t[ok]
    if y.size < 3:
        return np.nan
    i, j = np.triu_indices(y.size, k=1)
    return float(np.median((y[j] - y[i]) / (t[j] - t[i])))


def _s_and_var(y):
    n = y.size
    i, j = np.triu_indices(n, k=1)
    s = np.sign(y[j] - y[i]).sum()
    # variance with tie correction
    _, counts = np.unique(y, return_counts=True)
    ties = counts[counts > 1]
    var_s = (n * (n - 1) * (2 * n + 5) - (ties * (ties - 1) * (2 * ties + 5)).sum()) / 18.0
    return s, var_s


def mann_kendall(y, yue_wang=False, alpha=0.05):
    """Mann-Kendall test. Returns (z, p, sen_slope).

    yue_wang=True applies the Yue & Wang (2004) variance correction for
    serial correlation: the variance is inflated by n/n*, where n* is the
    effective sample size from the lag-k autocorrelations of the detrended
    series. Use it for monthly or other autocorrelated data, where the
    plain test reports far too many 'significant' trends.
    """
    y = np.asarray(y, dtype=float)
    y = y[~np.isnan(y)]
    n = y.size
    if n < 4 or np.all(y == y[0]):
        return np.nan, np.nan, np.nan
    s, var_s = _s_and_var(y)
    slope = sen_slope(y)

    if yue_wang:
        t = np.arange(n)
        resid = y - slope * t
        resid = resid - resid.mean()
        denom = (resid ** 2).sum()
        k = np.arange(1, n)
        acf = np.array([(resid[:-kk] * resid[kk:]).sum() / denom for kk in k])
        corr = 1 + 2 * ((n - k) * acf).sum() / n
        var_s = var_s * max(corr, 1e-9)

    if s > 0:
        z = (s - 1) / np.sqrt(var_s)
    elif s < 0:
        z = (s + 1) / np.sqrt(var_s)
    else:
        z = 0.0
    p = 2 * (1 - stats.norm.cdf(abs(z)))
    return float(z), float(p), slope


def fdr_bh(p, alpha=0.05):
    """Benjamini-Hochberg: boolean mask of p-values that stay significant
    when controlling the false discovery rate across many grid cells."""
    p = np.asarray(p, dtype=float)
    flat = p.ravel()
    ok = ~np.isnan(flat)
    pv = flat[ok]
    m = pv.size
    out = np.zeros_like(flat, dtype=bool)
    if m == 0:
        return out.reshape(p.shape)
    order = np.argsort(pv)
    thresh = alpha * np.arange(1, m + 1) / m
    below = pv[order] <= thresh
    if below.any():
        kmax = np.nonzero(below)[0].max()
        sig = np.zeros(m, dtype=bool)
        sig[order[:kmax + 1]] = True
        out[np.nonzero(ok)[0]] = sig
    return out.reshape(p.shape)


# ---------------------------------------------------------------------------
# Geometry
# ---------------------------------------------------------------------------
def lat_weights(lat):
    """Area weights proportional to cos(latitude) for a regular lat/lon grid."""
    return np.cos(np.deg2rad(np.asarray(lat, dtype=float)))


def _xyz(lon, lat):
    lon, lat = np.deg2rad(lon), np.deg2rad(lat)
    return np.column_stack([np.cos(lat) * np.cos(lon), np.cos(lat) * np.sin(lon), np.sin(lat)])


def regrid_idw(values, src_lon, src_lat, dst_lon, dst_lat, k=4, max_km=None, power=2.0):
    """Regrid data on a curvilinear (or any scattered) grid to target points.

    Works on the unit sphere, so it is immune to the 0/360 longitude seam and
    to converging meridians near the poles - two classic sources of silent
    regridding errors when people interpolate in lon/lat degrees.

    values   (..., ny, nx) source data; leading dims (e.g. time) are kept
    src_*    (ny, nx) source longitudes / latitudes in degrees
    dst_*    target longitudes / latitudes (any shape, same shape for both)
    max_km   targets farther than this from every source point become NaN
             (stops extrapolation outside the source domain)
    """
    values = np.asarray(values, dtype=float)
    lead = values.shape[:-2]
    src = values.reshape(lead + (-1,))
    tree = cKDTree(_xyz(np.ravel(src_lon), np.ravel(src_lat)))
    dst_shape = np.shape(dst_lon)
    q = _xyz(np.ravel(dst_lon), np.ravel(dst_lat))
    chord, idx = tree.query(q, k=k)
    dist_km = 2 * 6371.0 * np.arcsin(np.clip(chord / 2, 0, 1))   # chord -> great-circle km
    w = 1.0 / np.maximum(dist_km, 1e-6) ** power
    neigh = src[..., idx]                                         # (..., npts, k)
    valid = ~np.isnan(neigh)
    w_full = np.where(valid, w, 0.0)
    num = np.nansum(np.where(valid, neigh, 0.0) * w_full, axis=-1)
    den = w_full.sum(axis=-1)
    out = np.where(den > 0, num / np.where(den > 0, den, 1), np.nan)
    if max_km is not None:
        out = np.where(dist_km[:, 0] <= max_km, out, np.nan)
    return out.reshape(lead + dst_shape)
