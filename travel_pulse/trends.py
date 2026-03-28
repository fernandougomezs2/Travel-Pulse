from __future__ import annotations

from dataclasses import dataclass
from datetime import date, timedelta
from typing import Iterable
import warnings

import pandas as pd
import requests
from pytrends.request import TrendReq
from urllib.parse import quote

from travel_pulse.data import TREND_KEYWORDS, WIKI_TITLES

warnings.filterwarnings(
    "ignore",
    message=r"Downcasting object dtype arrays on \.fillna, \.ffill, \.bfill is deprecated",
    category=FutureWarning,
    module=r"pytrends\.request",
)


@dataclass
class TrendResult:
    keyword: str
    score: float
    recent_avg: float
    long_avg: float


def fetch_trends(country: str, keywords: Iterable[str]) -> list[TrendResult]:
    pytrends = TrendReq(hl="es-ES", tz=360)
    results: list[TrendResult] = []
    keywords_list = [k for k in keywords if k]
    if not keywords_list:
        return results

    with warnings.catch_warnings():
        warnings.filterwarnings(
            "ignore",
            message=r"Downcasting object dtype arrays on \.fillna, \.ffill, \.bfill is deprecated",
            category=FutureWarning,
        )
        pytrends.build_payload(keywords_list, timeframe="today 3-m", geo=country)
        data = pytrends.interest_over_time()
    if data.empty:
        return results

    for kw in keywords_list:
        series = data[kw].astype(float)
        if series.empty:
            continue
        recent = series.tail(7).mean()
        long = series.mean()
        if long == 0:
            score = 0.0
        else:
            score = (recent / long) * 100
        results.append(TrendResult(keyword=kw, score=score, recent_avg=recent, long_avg=long))

    return results


def trends_to_frame(trends: list[TrendResult], source: str) -> pd.DataFrame:
    return pd.DataFrame([
        {
            "Destino": t.keyword,
            "TendenciaScore": round(t.score, 2),
            "Tendencia7d": round(t.recent_avg, 2),
            "Tendencia90d": round(t.long_avg, 2),
            "FuenteTendencia": source,
        }
        for t in trends
    ])


def _wiki_project_for_country(country: str) -> str:
    spanish = {"MX", "ES", "AR", "CO", "PE", "CL", "GT", "EC", "BO", "UY", "PY", "PA", "CR", "SV", "HN", "NI", "DO"}
    if country.upper() in spanish:
        return "es.wikipedia.org"
    return "en.wikipedia.org"


def fetch_wikipedia_pageviews(country: str, destination_codes: Iterable[str]) -> list[TrendResult]:
    results: list[TrendResult] = []
    codes_list = [code for code in destination_codes if code]
    if not codes_list:
        return results

    project = _wiki_project_for_country(country)
    end = date.today() - timedelta(days=1)
    start = end - timedelta(days=90)

    for code in codes_list:
        candidate_titles = WIKI_TITLES.get(code, [TREND_KEYWORDS.get(code, code)])
        for title in candidate_titles:
            article = quote(title.replace(" ", "_"))
            url = (
                "https://wikimedia.org/api/rest_v1/metrics/pageviews/per-article/"
                f"{project}/all-access/user/{article}/daily/"
                f"{start:%Y%m%d}/{end:%Y%m%d}"
            )
            try:
                resp = requests.get(url, timeout=20)
                if not resp.ok:
                    continue
                data = resp.json().get("items", [])
            except (requests.RequestException, ValueError):
                continue

            if not data:
                continue

            views = pd.Series([item.get("views", 0) for item in data], dtype=float)
            if views.empty:
                continue
            recent = views.tail(7).mean()
            long = views.mean()
            score = 0.0 if long == 0 else (recent / long) * 100
            results.append(TrendResult(keyword=code, score=score, recent_avg=recent, long_avg=long))
            break

    return results


def fetch_trends_with_fallback(country: str, destination_codes: Iterable[str]) -> pd.DataFrame:
    codes = [code for code in destination_codes if code]
    keywords = [TREND_KEYWORDS.get(code, code) for code in codes]
    try:
        trends = fetch_trends(country, keywords)
    except Exception:
        trends = []
    if trends:
        return trends_to_frame(trends, "Google Trends")

    wiki = fetch_wikipedia_pageviews(country, codes)
    if wiki:
        return trends_to_frame(wiki, "Wikipedia Pageviews")

    return pd.DataFrame()
