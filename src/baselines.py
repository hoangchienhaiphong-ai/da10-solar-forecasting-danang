"""Domain-standard solar forecasting baselines (zero temporal leakage).

Implements:
1. RawPersistenceRegressor: y_hat(t+1) = ALLSKY_t
2. DOYClimatologyRegressor: Circularly smoothed multi-year mean by DOY fitted ONLY on training slice
3. SmartPersistenceRegressor: y_hat(t+1) = KT_t * TOA_SW_DWN_next
"""

from __future__ import annotations

import numpy as np
import pandas as pd
from sklearn.base import BaseEstimator, RegressorMixin


class RawPersistenceRegressor(BaseEstimator, RegressorMixin):
    """Baseline 1: Raw Persistence y_hat_{t+1} = ALLSKY_t."""

    def fit(self, X: pd.DataFrame, y: np.ndarray | pd.Series | None = None) -> "RawPersistenceRegressor":
        if "ALLSKY_t" not in X.columns:
            raise ValueError("X must contain 'ALLSKY_t'")
        self.is_fitted_ = True
        return self

    def predict(self, X: pd.DataFrame) -> np.ndarray:
        return np.asarray(X["ALLSKY_t"], dtype=float)


class SmartPersistenceRegressor(BaseEstimator, RegressorMixin):
    """Baseline 3: Smart Persistence via clearness index y_hat_{t+1} = KT_t * TOA_SW_DWN_next."""

    def fit(self, X: pd.DataFrame, y: np.ndarray | pd.Series | None = None) -> "SmartPersistenceRegressor":
        for col in ("KT_t", "TOA_SW_DWN_next"):
            if col not in X.columns:
                raise ValueError(f"X must contain '{col}'")
        self.is_fitted_ = True
        return self

    def predict(self, X: pd.DataFrame) -> np.ndarray:
        pred = np.asarray(X["KT_t"], dtype=float) * np.asarray(X["TOA_SW_DWN_next"], dtype=float)
        return np.clip(pred, 0.0, None)


class DOYClimatologyRegressor(BaseEstimator, RegressorMixin):
    """Baseline 2: Day-of-Year Climatology fitted strictly on training targets.

    Reconstructs target DOY (`1..366`) from `(sin_DOY_next, cos_DOY_next)` so it works cleanly
    inside scikit-learn `TimeSeriesSplit` pipelines using only `X` and `y` of the training fold!
    Applies circular moving window (`+-half_window` days) across the 366-day cycle to reduce
    single-day sampling noise without touching validation/test data.
    """

    def __init__(self, half_window: int = 7) -> None:
        self.half_window = half_window

    @staticmethod
    def _extract_doy(X: pd.DataFrame) -> np.ndarray:
        angles = np.arctan2(np.asarray(X["sin_DOY_next"], dtype=float), np.asarray(X["cos_DOY_next"], dtype=float))
        angles = np.mod(angles, 2.0 * np.pi)
        doy = np.rint(angles * 365.25 / (2.0 * np.pi)).astype(int)
        doy = np.where(doy <= 0, 366, doy)
        return np.clip(doy, 1, 366)

    def fit(self, X: pd.DataFrame, y: np.ndarray | pd.Series) -> "DOYClimatologyRegressor":
        y_arr = np.asarray(y, dtype=float)
        train_doy = self._extract_doy(X)
        global_mean = float(np.nanmean(y_arr))
        raw_curve = np.full(366, np.nan, dtype=float)
        for d in range(1, 367):
            vals = y_arr[train_doy == d]
            if len(vals) > 0:
                raw_curve[d - 1] = float(np.mean(vals))
        # Fill leap day 366 if absent in small early CV fold using neighbors
        s = pd.Series(raw_curve).interpolate(limit_direction="both").fillna(global_mean).to_numpy()
        if self.half_window > 0:
            padded = np.concatenate([s[-self.half_window :], s, s[: self.half_window]])
            kernel = np.ones(2 * self.half_window + 1, dtype=float) / (2 * self.half_window + 1)
            smoothed = np.convolve(padded, kernel, mode="valid")
        else:
            smoothed = s
        self.doy_lookup_ = smoothed
        self.global_mean_ = global_mean
        return self

    def predict(self, X: pd.DataFrame) -> np.ndarray:
        doy = self._extract_doy(X)
        return self.doy_lookup_[doy - 1]
