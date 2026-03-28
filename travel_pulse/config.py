import os
from dataclasses import dataclass
from datetime import date, timedelta


@dataclass(frozen=True)
class Settings:
    origin: str
    country: str
    max_destinations: int
    cache_hours: int
    daily_query_limit: int
    depart_days_ahead: int
    trip_length_days: int


def load_settings() -> Settings:
    return Settings(
        origin=os.getenv("TP_ORIGIN", "MEX"),
        country=os.getenv("TP_COUNTRY", "MX"),
        max_destinations=int(os.getenv("TP_MAX_DESTINATIONS", "6")),
        cache_hours=int(os.getenv("TP_CACHE_HOURS", "6")),
        daily_query_limit=int(os.getenv("TP_DAILY_QUERY_LIMIT", "20")),
        depart_days_ahead=int(os.getenv("TP_DEPART_DAYS_AHEAD", "30")),
        trip_length_days=int(os.getenv("TP_TRIP_LENGTH_DAYS", "7")),
    )


def default_trip_window(settings: Settings) -> tuple[str, str]:
    depart = date.today() + timedelta(days=settings.depart_days_ahead)
    ret = depart + timedelta(days=settings.trip_length_days)
    return depart.isoformat(), ret.isoformat()
