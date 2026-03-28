from __future__ import annotations

import pandas as pd


def compute_scores(frame: pd.DataFrame) -> pd.DataFrame:
    if frame.empty:
        return frame

    df = frame.copy()

    price_min = df["Precio"].min()
    price_max = df["Precio"].max()

    if price_max == price_min:
        df["PrecioScore"] = 50.0
    else:
        df["PrecioScore"] = (1 - (df["Precio"] - price_min) / (price_max - price_min)) * 100

    df["OportunidadScore"] = (df["PrecioScore"] * 0.6) + (df["TendenciaScore"] * 0.4)

    def label(score: float) -> str:
        if score >= 70:
            return "ALTA"
        if score >= 50:
            return "MEDIA"
        return "BAJA"

    df["Oportunidad"] = df["OportunidadScore"].apply(label)
    return df