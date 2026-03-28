from pathlib import Path

import pandas as pd

from travel_pulse.storage import Storage


def test_consume_trend_query_respects_daily_limit(tmp_path: Path) -> None:
    storage = Storage(path=tmp_path / "travel_pulse.sqlite")

    allowed, used = storage.consume_trend_query(2)
    assert allowed is True
    assert used == 1

    allowed, used = storage.consume_trend_query(2)
    assert allowed is True
    assert used == 2

    allowed, used = storage.consume_trend_query(2)
    assert allowed is False
    assert used == 2
    assert storage.daily_trend_usage() == 2


def test_latest_prices_returns_most_recent_value_per_destination(tmp_path: Path) -> None:
    storage = Storage(path=tmp_path / "travel_pulse.sqlite")

    first = pd.DataFrame(
        [
            {
                "Destino": "CUN",
                "Precio": 3200.0,
                "TendenciaScore": 60.0,
                "OportunidadScore": 70.0,
            }
        ]
    )
    second = pd.DataFrame(
        [
            {
                "Destino": "CUN",
                "Precio": 3500.0,
                "TendenciaScore": 55.0,
                "OportunidadScore": 65.0,
            },
            {
                "Destino": "MIA",
                "Precio": 4100.0,
                "TendenciaScore": 50.0,
                "OportunidadScore": 60.0,
            },
        ]
    )

    storage.save_snapshot(first)
    storage.save_snapshot(second)

    assert storage.latest_prices(["CUN", "MIA"]) == {"CUN": 3500.0, "MIA": 4100.0}
