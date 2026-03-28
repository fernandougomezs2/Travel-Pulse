import pandas as pd

from travel_pulse.trends import TrendResult, fetch_trends_with_fallback


def test_fetch_trends_with_fallback_prefers_google_trends(monkeypatch) -> None:
    def fake_fetch_trends(country: str, keywords: list[str]) -> list[TrendResult]:
        return [TrendResult(keyword="Cancun", score=120.0, recent_avg=48.0, long_avg=40.0)]

    def fake_fetch_wikipedia_pageviews(country: str, destination_codes: list[str]) -> list[TrendResult]:
        raise AssertionError("Wikipedia fallback should not run when Trends has data")

    monkeypatch.setattr("travel_pulse.trends.fetch_trends", fake_fetch_trends)
    monkeypatch.setattr("travel_pulse.trends.fetch_wikipedia_pageviews", fake_fetch_wikipedia_pageviews)

    frame = fetch_trends_with_fallback("MX", ["CUN"])

    assert isinstance(frame, pd.DataFrame)
    assert frame.iloc[0]["FuenteTendencia"] == "Google Trends"


def test_fetch_trends_with_fallback_uses_wikipedia_when_trends_fails(monkeypatch) -> None:
    def fake_fetch_trends(country: str, keywords: list[str]) -> list[TrendResult]:
        raise RuntimeError("temporary error")

    def fake_fetch_wikipedia_pageviews(country: str, destination_codes: list[str]) -> list[TrendResult]:
        return [TrendResult(keyword="CUN", score=95.0, recent_avg=19.0, long_avg=20.0)]

    monkeypatch.setattr("travel_pulse.trends.fetch_trends", fake_fetch_trends)
    monkeypatch.setattr("travel_pulse.trends.fetch_wikipedia_pageviews", fake_fetch_wikipedia_pageviews)

    frame = fetch_trends_with_fallback("MX", ["CUN"])

    assert isinstance(frame, pd.DataFrame)
    assert frame.iloc[0]["Destino"] == "CUN"
    assert frame.iloc[0]["FuenteTendencia"] == "Wikipedia Pageviews"
