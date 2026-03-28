DESTINATIONS = {
    "CUN": {
        "label": "Cancun",
        "trend_term": "Cancun",
        "wiki_titles": ["Cancun", "Cancun, Quintana Roo"],
    },
    "MIA": {
        "label": "Miami",
        "trend_term": "Miami",
        "wiki_titles": ["Miami", "Miami, Florida"],
    },
    "MAD": {
        "label": "Madrid",
        "trend_term": "Madrid",
        "wiki_titles": ["Madrid"],
    },
    "LIM": {
        "label": "Lima",
        "trend_term": "Lima",
        "wiki_titles": ["Lima", "Lima, Peru"],
    },
    "BOG": {
        "label": "Bogota",
        "trend_term": "Bogota",
        "wiki_titles": ["Bogota", "Bogota, D.C."],
    },
    "GDL": {
        "label": "Guadalajara",
        "trend_term": "Guadalajara",
        "wiki_titles": ["Guadalajara", "Guadalajara, Jalisco"],
    },
}

DEFAULT_DESTINATIONS = list(DESTINATIONS.keys())
DESTINATION_LABELS = {code: data["label"] for code, data in DESTINATIONS.items()}
TREND_KEYWORDS = {code: data["trend_term"] for code, data in DESTINATIONS.items()}
WIKI_TITLES = {code: data["wiki_titles"] for code, data in DESTINATIONS.items()}
