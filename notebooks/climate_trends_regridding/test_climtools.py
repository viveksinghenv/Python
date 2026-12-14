"""Checks climtools against reference implementations. Run: python -m pytest -q"""
import numpy as np
import pymannkendall as pmk

from climtools import fdr_bh, mann_kendall, regrid_idw, sen_slope

rng = np.random.default_rng(42)


def test_mk_matches_pymannkendall():
    for _ in range(20):
        y = np.cumsum(rng.normal(size=40)) + 0.05 * np.arange(40)
        z, p, s = mann_kendall(y)
        ref = pmk.original_test(y)
        assert np.isclose(z, ref.z) and np.isclose(p, ref.p) and np.isclose(s, ref.slope)


def test_yue_wang_matches_pymannkendall():
    for _ in range(10):
        y = np.cumsum(rng.normal(size=60))
        z, p, _ = mann_kendall(y, yue_wang=True)
        ref = pmk.yue_wang_modification_test(y)
        assert np.isclose(z, ref.z, rtol=1e-6) and np.isclose(p, ref.p, rtol=1e-6)


def test_mk_handles_ties_and_nans():
    y = np.array([1, 1, 2, 2, np.nan, 3, 3, 4, 4, 5], dtype=float)
    z, p, s = mann_kendall(y)
    ref = pmk.original_test(y[~np.isnan(y)])
    assert np.isclose(z, ref.z) and p < 0.01 and s > 0


def test_sen_slope_exact_line():
    assert np.isclose(sen_slope(3 + 0.5 * np.arange(25)), 0.5)


def test_fdr_bh_known_case():
    p = np.array([0.001, 0.008, 0.039, 0.041, 0.042, 0.06, 0.074, 0.205, 0.212, 0.216])
    assert fdr_bh(p, 0.05).sum() == 2


def test_regrid_idw_recovers_smooth_field_across_dateline():
    lon, lat = np.meshgrid((np.linspace(170, 190, 41) + 180) % 360 - 180, np.linspace(40, 60, 41))  # -180..180 seam inside
    field = np.cos(np.deg2rad(lat))                       # smooth, depends on lat only
    tlon, tlat = np.meshgrid([175.0, 179.9, -179.5, 185.0], [45.0, 55.0])          # 185 = -175, other convention
    out = regrid_idw(field, lon, lat, tlon, tlat)
    assert np.allclose(out, np.cos(np.deg2rad(tlat)), atol=2e-3)
