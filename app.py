import base64
import json
import io
import os
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import plotly.express as px
import requests
import streamlit as st
from dotenv import load_dotenv

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
except ModuleNotFoundError:
    Workbook = None
    Font = None
    PatternFill = None

from travel_pulse.config import default_trip_window, load_settings
from travel_pulse.data import DEFAULT_DESTINATIONS, DESTINATION_LABELS
from travel_pulse.scoring import compute_scores
from travel_pulse.storage import Storage
from travel_pulse.trends import fetch_trends_with_fallback

load_dotenv()

st.set_page_config(page_title="Travel Pulse", layout="wide")

settings = load_settings()
storage = Storage(path=Path("data/travel_pulse.sqlite"))
logo_path = Path("logo2.png")
logo_data_uri = ""
PRICE_MODE_LABEL = "Modo: Precios estimados"
AGENCY_TONE = "Cercano"
GROQ_API_KEY = os.getenv("GROQ_API_KEY", "").strip()
GROQ_MODEL = os.getenv("GROQ_MODEL", "llama-3.3-70b-versatile").strip()
if logo_path.exists():
    logo_data_uri = base64.b64encode(logo_path.read_bytes()).decode("ascii")


def parse_destinations(raw: str) -> list[str]:
    return [d.strip().upper() for d in raw.split(",") if d.strip()]


def get_brand_copy(tone: str) -> dict[str, str]:
    if tone == "Premium":
        return {
            "hero_title": "Presenta oportunidades de viaje con una lectura comercial impecable",
            "hero_copy": (
                "Un tablero ejecutivo para priorizar destinos, anticipar la demanda y respaldar cada propuesta "
                "con una narrativa clara para clientes."
            ),
            "hero_badge": "Diseñado para decisiones comerciales y presentaciones a cliente",
            "hero_subtitle": "Resumen ejecutivo listo para presentar",
            "status_ready": "Generando un resumen comercial con tendencias y precios estimados.",
            "status_empty": "Hoy no hubo senales nuevas; mantenemos la vista con datos de respaldo.",
            "sidebar_caption": "Menos destinos por corrida da una lectura mas limpia y accionable.",
            "opportunities_caption": "Ranking priorizado para orientar la siguiente accion comercial.",
            "calendar_caption": "Pauta sugerida para calendarizar la promocion con mayor claridad.",
            "history_title": "Historial ejecutivo",
            "export_label": "Exportar reporte comercial",
            "report_title": "Reporte comercial Travel Pulse",
            "metrics": {
                "destination": "Destino top",
                "score": "Score comercial",
                "trend": "Prioridad",
                "price": "Nivel de precio",
            },
        }
    return {
        "hero_title": "Decide rapido que destino mover hoy y cuando impulsarlo",
        "hero_copy": (
            "Un tablero claro para el equipo comercial: detecta oportunidades, prioriza destinos y convierte "
            "la informacion en una recomendacion lista para accionar."
        ),
        "hero_badge": "Pensado para equipos que necesitan decidir con rapidez",
        "hero_subtitle": "Resumen comercial listo para usar",
        "status_ready": "Listo. Armando una lectura comercial con tendencias y precios estimados.",
        "status_empty": "No hubo datos nuevos hoy; mostraremos la vista con respaldo disponible.",
        "sidebar_caption": "Si el mercado aprieta, reduce la lista de destinos para afinar la lectura.",
        "opportunities_caption": "Lo primero que ves es lo que mas conviene empujar en este momento.",
        "calendar_caption": "Sugerencia simple por mes para calendarizar mejor la promocion.",
        "history_title": "Historial comercial",
        "export_label": "Exportar reporte comercial",
        "report_title": "Reporte comercial Travel Pulse",
        "metrics": {
            "destination": "Destino recomendado",
            "score": "Score comercial",
            "trend": "Tendencia",
        "price": "Nivel de precio",
        },
    }


def format_currency(value: float, currency_code: str) -> str:
    return f"{currency_code} {value:,.0f}"


def format_currency_range(low: float, high: float, currency_code: str) -> str:
    if pd.isna(low) or pd.isna(high):
        return "Sin rango"
    low_value = format_currency(float(low), currency_code)
    high_value = format_currency(float(high), currency_code)
    if low_value == high_value:
        return low_value
    return f"{low_value} - {high_value}"


def classify_price_band(price_score: float) -> str:
    if pd.isna(price_score):
        return "MEDIO"
    if float(price_score) >= 67:
        return "BARATO"
    if float(price_score) >= 34:
        return "MEDIO"
    return "CARO"


def build_report(frame: pd.DataFrame, currency_code: str, tone: str) -> str:
    brand_copy = get_brand_copy(tone)
    created_at = datetime.now().strftime("%Y-%m-%d %H:%M")
    lines = [brand_copy["report_title"], f"Generado: {created_at}", ""]
    if frame.empty:
        lines.append("No hay datos disponibles para este reporte.")
        return "\n".join(lines)

    top = frame.iloc[0]
    lines.extend(
        [
            f"Destino recomendado: {top['Nombre']}",
            f"Score de oportunidad: {top['OportunidadScore']:.1f}",
            f"Nivel de precio en temporada: {top['NivelPrecio']}",
            f"Fuente de tendencia: {top['FuenteTendencia']}",
            "",
            "Top oportunidades:",
        ]
    )
    for idx, (_, row) in enumerate(frame.head(5).iterrows(), start=1):
        lines.append(
            f"{idx}. {row['Nombre']} | Score {row['OportunidadScore']:.1f} | "
            f"Nivel de precio {row['NivelPrecio']} | "
            f"Prioridad {row['Oportunidad']}"
        )
    return "\n".join(lines)


def build_excel_report(frame: pd.DataFrame, currency_code: str, tone: str, recent: pd.DataFrame) -> bytes:
    if Workbook is None or Font is None or PatternFill is None:
        raise RuntimeError("openpyxl no esta disponible")

    brand_copy = get_brand_copy(tone)
    created_at = datetime.now().strftime("%Y-%m-%d %H:%M")
    output = io.BytesIO()
    workbook = Workbook()

    accent_fill = PatternFill("solid", fgColor="111111")
    section_fill = PatternFill("solid", fgColor="1F1F1F")
    header_font = Font(color="FFFFFF", bold=True)
    title_font = Font(color="111111", bold=True, size=14)

    summary = workbook.active
    summary.title = "Resumen"
    summary["A1"] = "Travel Pulse"
    summary["A1"].font = title_font
    summary["A2"] = brand_copy["report_title"]
    summary["A3"] = f"Generado: {created_at}"
    summary["A4"] = f"Moneda: {currency_code}"
    summary["A5"] = "Nivel de precio: lectura relativa del destino en temporada"
    summary["A7"] = "KPIs"
    summary["A7"].font = header_font
    summary["A7"].fill = accent_fill
    summary["A8"] = "Destino top"
    summary["B8"] = "Score comercial"
    summary["C8"] = "Tendencia"
    summary["D8"] = "Nivel de precio"
    summary["E8"] = "Contexto"
    for cell in summary[8]:
        cell.font = header_font
        cell.fill = section_fill

    if frame.empty:
        summary["A9"] = "Sin datos disponibles"
    else:
        top = frame.iloc[0]
        summary["A9"] = top["Nombre"]
        summary["B9"] = float(top["OportunidadScore"])
        summary["C9"] = top["Oportunidad"]
        summary["D9"] = top["NivelPrecio"]
        summary["E9"] = top["FuentePrecio"]
        summary["A11"] = "Top oportunidades"
        summary["A11"].font = header_font
        summary["A11"].fill = accent_fill
        for row_idx, (_, row) in enumerate(frame.head(5).iterrows(), start=12):
            summary[f"A{row_idx}"] = f"{row_idx - 11}. {row['Nombre']}"
            summary[f"B{row_idx}"] = float(row["OportunidadScore"])
            summary[f"C{row_idx}"] = row["Oportunidad"]
            summary[f"D{row_idx}"] = row["NivelPrecio"]
            summary[f"E{row_idx}"] = row["FuentePrecio"]

    opportunities = workbook.create_sheet("Oportunidades")
    opp_cols = [
        "Nombre",
        "Destino",
        "NivelPrecio",
        "FuentePrecio",
        "TendenciaScore",
        "FuenteTendencia",
        "Oportunidad",
        "OportunidadScore",
    ]
    opp_frame = frame.reindex(columns=opp_cols).copy()
    opp_frame.loc[:, "OportunidadScore"] = opp_frame["OportunidadScore"].map(lambda value: float(value) if pd.notna(value) else "")
    opportunities.append(["Travel Pulse", brand_copy["report_title"], created_at])
    opportunities.append([])
    if not opp_frame.empty:
        opportunities.append(list(opp_frame.columns))
        for row in opp_frame.itertuples(index=False):
            opportunities.append(list(row))
        for cell in opportunities[3]:
            cell.font = header_font
            cell.fill = section_fill

    calendar_sheet = workbook.create_sheet("Calendario")
    recent_calendar = recent if not recent.empty else pd.DataFrame()
    calendar_frame = build_promo_calendar(frame, recent_calendar, months_ahead=6)
    calendar_sheet.append(["Travel Pulse", "Calendario de promocion", created_at])
    calendar_sheet.append([])
    if not calendar_frame.empty:
        calendar_sheet.append(list(calendar_frame.columns))
        for row in calendar_frame.itertuples(index=False):
            calendar_sheet.append(list(row))
        for cell in calendar_sheet[3]:
            cell.font = header_font
            cell.fill = section_fill

    for sheet in workbook.worksheets:
        for column_cells in sheet.columns:
            max_length = 0
            column_letter = column_cells[0].column_letter
            for cell in column_cells:
                try:
                    cell_value = str(cell.value) if cell.value is not None else ""
                    max_length = max(max_length, len(cell_value))
                except Exception:
                    continue
            sheet.column_dimensions[column_letter].width = min(max_length + 2, 34)

    workbook.save(output)
    return output.getvalue()


def generate_ig_idea_with_groq(payload: dict[str, str]) -> dict[str, str]:
    if not GROQ_API_KEY:
        return {"idea": "", "hashtags": "", "error": "Falta configurar GROQ_API_KEY.", "note": ""}

    prompt = (
        "Eres copywriter de una agencia de viajes. Devuelve una idea corta para un carrusel de Instagram "
        "y una lista de 8-12 hashtags en espanol. Usa tono comercial, directo y positivo. "
        "Responde en JSON con claves: idea, hashtags."
        f"\nDestino: {payload['destino']}"
        f"\nScore: {payload['score']}"
        f"\nTendencia: {payload['tendencia']}"
        f"\nNivel de precio: {payload['precio']}"
        f"\nFuente: {payload['fuente']}"
    )

    def fallback_parse(content: str) -> tuple[str, str]:
        lines = [line.strip(" -*•\t") for line in content.splitlines() if line.strip()]
        hashtags: list[str] = []
        idea_parts: list[str] = []
        for line in lines:
            hashtags.extend(re.findall(r"#\w+", line))
            cleaned = re.sub(r"#\w+", "", line).strip(" -•")
            if cleaned:
                idea_parts.append(cleaned)
        idea = " ".join(idea_parts).strip()
        idea = idea[:400]
        hashtags = " ".join(dict.fromkeys(hashtags))
        return idea, hashtags

    def wrap_response(idea: str, hashtags: str, error: str = "", note: str = "") -> dict[str, str]:
        return {"idea": idea, "hashtags": hashtags, "error": error, "note": note}

    try:
        response = requests.post(
            "https://api.groq.com/openai/v1/chat/completions",
            headers={"Authorization": f"Bearer {GROQ_API_KEY}", "Content-Type": "application/json"},
            json={
                "model": GROQ_MODEL,
                "messages": [
                    {"role": "system", "content": "Responde solo JSON valido."},
                    {"role": "user", "content": prompt},
                ],
                "temperature": 0.6,
                "max_tokens": 220,
            },
            timeout=25,
        )
    except requests.RequestException:
        return wrap_response("", "", "No se pudo conectar con Groq. Revisa tu red e intenta otra vez.")

    if response.status_code == 429:
        return wrap_response("", "", "Groq respondio con limite de uso (429). Espera un momento y vuelve a intentar.")
    if response.status_code in {401, 403}:
        return wrap_response("", "", "Groq rechazo la llave o permisos. Revisa GROQ_API_KEY.")
    if not response.ok:
        return wrap_response("", "", f"Groq devolvio un error HTTP {response.status_code}.")

    try:
        payload_json = response.json()
        content = payload_json["choices"][0]["message"]["content"].strip()
    except (ValueError, KeyError, IndexError, TypeError):
        return wrap_response("", "", "Groq respondio en un formato inesperado. Intenta de nuevo.")

    if content.startswith("```"):
        content = content.strip("`")
        if content.startswith("json"):
            content = content[4:].strip()

    try:
        data = json.loads(content)
        idea = str(data.get("idea", "")).strip()
        hashtags = str(data.get("hashtags", "")).strip()
        return wrap_response(idea, hashtags)
    except json.JSONDecodeError:
        idea, hashtags = fallback_parse(content)
        if idea or hashtags:
            return wrap_response(
                idea,
                hashtags,
                note="Groq no devolvio JSON limpio; use una extraccion de respaldo.",
            )
        return wrap_response("", "", "Groq devolvio texto no estructurado. Intenta de nuevo.")


def groq_limit_rows(model: str) -> list[dict[str, str]]:
    limits = {
        "llama-3.3-70b-versatile": {
            "RPM": "30",
            "RPD": "1K",
            "TPM": "12K",
            "TPD": "100K",
            "Contexto": "131,072",
            "Salida max.": "32,768",
        },
        "llama-3.1-8b-instant": {
            "RPM": "30",
            "RPD": "14.4K",
            "TPM": "6K",
            "TPD": "500K",
            "Contexto": "131,072",
            "Salida max.": "No publicado",
        },
    }
    model_limits = limits.get(model, {})
    return [{"Metrica": key, "Valor": value} for key, value in model_limits.items()]


@st.cache_data(ttl=settings.cache_hours * 3600)
def load_prices(
    origin_code: str,
    destinations: list[str],
    depart_date: str,
    return_date: str,
    currency_code: str,
) -> dict[str, float]:
    return {}


@st.cache_data(ttl=settings.cache_hours * 3600)
def load_trends(storage_path: str, country_code: str, destinations: list[str], daily_limit: int, day_key: str) -> pd.DataFrame:
    trend_storage = Storage(path=Path(storage_path))
    quota_ok, _ = trend_storage.consume_trend_query(daily_limit)
    if not quota_ok:
        return pd.DataFrame()
    return fetch_trends_with_fallback(country_code, destinations)


def _mock_price(code: str) -> float:
    base = sum(ord(ch) for ch in code) % 6500
    return float(1500 + base)


def _destination_price_bias(code: str) -> float:
    bucket = sum(ord(ch) for ch in code) % 11
    return (bucket - 5) * 0.015


def _trend_price_adjustment(trend_score: float | None) -> float:
    if trend_score is None or pd.isna(trend_score):
        return 0.0
    normalized = (float(trend_score) - 100.0) / 100.0
    return max(min(normalized * 0.12, 0.08), -0.08)


def _confidence_to_pct(confidence: str) -> int:
    mapping = {"Alta": 85, "Media": 65, "Baja": 45}
    return mapping.get(confidence, 50)


def _price_range_from_stats(base_price: float, confidence: str, dest_hist: pd.Series) -> tuple[float, float]:
    if base_price <= 0:
        return 0.0, 0.0

    if dest_hist is not None and not dest_hist.empty and len(dest_hist) >= 2:
        pct_spread = float(dest_hist.std(ddof=0) / dest_hist.median()) if dest_hist.median() else 0.0
        spread = max(min(pct_spread, 0.35), 0.08)
    else:
        spread = {"Alta": 0.08, "Media": 0.13, "Baja": 0.18}.get(confidence, 0.13)

    low = base_price * (1 - spread)
    high = base_price * (1 + spread)
    return round(max(low, 0.0), 0), round(max(high, 0.0), 0)


def estimate_prices_from_history(
    storage_instance: Storage,
    destinations: list[str],
    trends_frame: pd.DataFrame,
) -> dict[str, dict[str, object]]:
    history = storage_instance.recent_snapshots(limit=1500)
    history = history.copy()
    if history.empty:
        trend_lookup = {}
        if not trends_frame.empty and "Destino" in trends_frame.columns and "TendenciaScore" in trends_frame.columns:
            trend_lookup = dict(zip(trends_frame["Destino"], trends_frame["TendenciaScore"]))
        return {
            code: {
                "precio": round(_mock_price(code), 0),
                "precio_min": round(_mock_price(code) * 0.82, 0),
                "precio_max": round(_mock_price(code) * 1.18, 0),
                "source": "Modelo base",
                "confidence": "Baja",
            }
            for code in destinations
        }

    history["precio"] = pd.to_numeric(history["precio"], errors="coerce")
    history = history.dropna(subset=["precio"])
    if history.empty:
        return {
            code: {
                "precio": round(_mock_price(code), 0),
                "precio_min": round(_mock_price(code) * 0.82, 0),
                "precio_max": round(_mock_price(code) * 1.18, 0),
                "source": "Modelo base",
                "confidence": "Baja",
            }
            for code in destinations
        }

    global_median = float(history["precio"].median())
    trend_lookup = {}
    if not trends_frame.empty and "Destino" in trends_frame.columns and "TendenciaScore" in trends_frame.columns:
        trend_lookup = dict(zip(trends_frame["Destino"], trends_frame["TendenciaScore"]))

    estimates: dict[str, dict[str, object]] = {}
    for code in destinations:
        dest_hist = history.loc[history["destino"] == code, "precio"]
        trend_score = trend_lookup.get(code)
        bias = _destination_price_bias(code)
        trend_adjustment = _trend_price_adjustment(trend_score)

        if not dest_hist.empty:
            dest_median = float(dest_hist.median())
            blended_base = (dest_median * 0.75) + (global_median * 0.25)
            confidence = "Alta" if len(dest_hist) >= 4 else "Media"
            source = "Historial propio"
        else:
            blended_base = global_median if global_median > 0 else _mock_price(code)
            confidence = "Media" if global_median > 0 else "Baja"
            source = "Historial general" if global_median > 0 else "Modelo base"

        estimated = blended_base * (1 + bias + trend_adjustment)
        low, high = _price_range_from_stats(estimated, confidence, dest_hist)
        estimates[code] = {
            "precio": round(max(estimated, 0.0), 0),
            "precio_min": low,
            "precio_max": high,
            "source": source,
            "confidence": confidence,
        }

    return estimates


def build_frame(
    storage_instance: Storage,
    origin_code: str,
    currency_code: str,
    destinations: list[str],
    trends_frame: pd.DataFrame,
) -> pd.DataFrame:
    depart_date, return_date = default_trip_window(settings)
    prices = load_prices(origin_code, destinations, depart_date, return_date, currency_code)
    price_source = {code: "Sin referencia" for code in destinations}
    price_confidence = {code: "Baja" for code in destinations}
    price_min = {code: None for code in destinations}
    price_max = {code: None for code in destinations}
    if not prices:
        estimated_prices = estimate_prices_from_history(storage_instance, destinations, trends_frame)
        prices = {code: float(stats["precio"]) for code, stats in estimated_prices.items()}
        for code, stats in estimated_prices.items():
            price_source[code] = str(stats["source"])
            price_confidence[code] = str(stats["confidence"])
            price_min[code] = float(stats["precio_min"])
            price_max[code] = float(stats["precio_max"])
    else:
        for code in prices:
            price_source[code] = "Fuente externa"
            price_confidence[code] = "Alta"
            price_min[code] = float(prices[code]) * 0.95
            price_max[code] = float(prices[code]) * 1.05

    df = pd.DataFrame({"Destino": destinations})
    df["Precio"] = df["Destino"].map(prices).astype("float64")
    df["FuentePrecio"] = df["Destino"].map(price_source)
    df["ConfianzaPrecio"] = df["Destino"].map(price_confidence)
    df["PrecioMin"] = df["Destino"].map(price_min).astype("float64")
    df["PrecioMax"] = df["Destino"].map(price_max).astype("float64")
    df["ConfianzaPct"] = df["ConfianzaPrecio"].map(_confidence_to_pct)
    df["RangoPrecio"] = df.apply(
        lambda row: format_currency_range(row["PrecioMin"], row["PrecioMax"], currency_code), axis=1
    )
    missing_price_mask = df["Precio"].isna()
    df.loc[missing_price_mask, "Precio"] = df.loc[missing_price_mask, "Destino"].map(_mock_price).astype("float64")
    df.loc[missing_price_mask, "FuentePrecio"] = "Modelo base"
    df.loc[missing_price_mask, "ConfianzaPrecio"] = "Baja"
    df.loc[missing_price_mask, "PrecioMin"] = df.loc[missing_price_mask, "Precio"] * 0.82
    df.loc[missing_price_mask, "PrecioMax"] = df.loc[missing_price_mask, "Precio"] * 1.18
    df.loc[missing_price_mask, "ConfianzaPct"] = 45
    df.loc[missing_price_mask, "RangoPrecio"] = df.loc[missing_price_mask].apply(
        lambda row: format_currency_range(row["PrecioMin"], row["PrecioMax"], currency_code), axis=1
    )

    if not trends_frame.empty:
        df = df.merge(trends_frame, on="Destino", how="left")
    else:
        df["TendenciaScore"] = 0.0
        df["FuenteTendencia"] = "Sin datos"

    if df["Precio"].isna().any():
        fallback_price = float(df["Precio"].median()) if df["Precio"].notna().any() else 0.0
        df["Precio"] = df["Precio"].fillna(fallback_price)
    if df["PrecioMin"].isna().any():
        df["PrecioMin"] = df["PrecioMin"].fillna(df["Precio"] * 0.85)
    if df["PrecioMax"].isna().any():
        df["PrecioMax"] = df["PrecioMax"].fillna(df["Precio"] * 1.15)
    df["RangoPrecio"] = df.apply(lambda row: format_currency_range(row["PrecioMin"], row["PrecioMax"], currency_code), axis=1)
    df["TendenciaScore"] = df["TendenciaScore"].fillna(0)
    if "FuenteTendencia" not in df.columns:
        df["FuenteTendencia"] = "Sin datos"
    else:
        df["FuenteTendencia"] = df["FuenteTendencia"].fillna("Sin datos")
    df = compute_scores(df)
    df["NivelPrecio"] = df["PrecioScore"].apply(classify_price_band)
    df["Nombre"] = df["Destino"].map(DESTINATION_LABELS).fillna(df["Destino"])
    df = df.sort_values("OportunidadScore", ascending=False)
    return df


def build_promo_calendar(frame: pd.DataFrame, recent: pd.DataFrame, months_ahead: int = 6) -> pd.DataFrame:
    months = pd.date_range(date.today(), periods=months_ahead, freq="MS")
    month_names = [
        "enero",
        "febrero",
        "marzo",
        "abril",
        "mayo",
        "junio",
        "julio",
        "agosto",
        "septiembre",
        "octubre",
        "noviembre",
        "diciembre",
    ]
    months_es = [f"{month_names[item.month - 1].title()} {item.year}" for item in months]

    if frame.empty:
        return pd.DataFrame({"Mes": months_es, "Destino recomendado": ["Sin datos"] * len(months_es), "Fuente": ["Sin datos"] * len(months_es)})

    top_n = max(1, min(5, len(frame)))
    candidates = frame.head(top_n)[["Destino", "Nombre"]].reset_index(drop=True)
    candidate_codes = set(candidates["Destino"].tolist())

    seasonal_scores: dict[int, dict[str, float]] = {}
    if not recent.empty:
        hist = recent.copy()
        hist["created_at"] = pd.to_datetime(hist["created_at"], errors="coerce", utc=True)
        hist = hist.dropna(subset=["created_at"])
        hist = hist[hist["destino"].isin(candidate_codes)]
        if not hist.empty:
            hist["month"] = hist["created_at"].dt.month
            grouped = (
                hist.groupby(["month", "destino"], as_index=False)["oportunidad_score"]
                .mean()
                .sort_values(["month", "oportunidad_score"], ascending=[True, False])
            )
            for month, chunk in grouped.groupby("month"):
                seasonal_scores[int(month)] = {
                    row["destino"]: float(row["oportunidad_score"]) for _, row in chunk.iterrows()
                }

    calendar_rows = []
    for idx, month in enumerate(months):
        month_score = seasonal_scores.get(int(month.month), {})
        selected_code = None
        source = "Rotacion top actual"
        if month_score:
            for code in candidates["Destino"].tolist():
                if code in month_score:
                    selected_code = code
                    source = "Pico historico por mes"
                    break
        if selected_code is None:
            selected_code = candidates.iloc[idx % top_n]["Destino"]

        selected_name = candidates.loc[candidates["Destino"] == selected_code, "Nombre"].iloc[0]
        calendar_rows.append(
            {"Mes": f"{month_names[month.month - 1].title()} {month.year}", "Destino recomendado": selected_name, "Fuente": source}
        )

    return pd.DataFrame(calendar_rows)


st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Fraunces:wght@500;600;700&family=Manrope:wght@400;500;600;700;800&display=swap');

    :root {
        --tp-black: #050505;
        --tp-black-2: #0b0b0b;
        --tp-panel: rgba(18, 18, 18, 0.92);
        --tp-panel-2: rgba(28, 28, 28, 0.92);
        --tp-border: rgba(255, 255, 255, 0.08);
        --tp-text: #f5f5f5;
        --tp-muted: #a1a1aa;
        --tp-accent: #f5f5f5;
    }

    .stApp {
        background:
            radial-gradient(circle at top center, rgba(255, 255, 255, 0.05), transparent 22%),
            linear-gradient(180deg, #000000 0%, var(--tp-black) 100%);
    }

    div[data-testid="stStatusWidget"] {
        display: none;
    }

    div[data-testid="stToolbarActions"] {
        display: none;
    }

    div[data-testid="stAppDeployButton"] {
        display: none;
    }

    button[data-testid="stAppDeployButton"] {
        display: none;
    }

    a[data-testid="stAppDeployButton"] {
        display: none;
    }

    #MainMenu {
        display: none;
    }

    html, body, [class*="css"] {
        font-family: "Manrope", sans-serif;
        color: var(--tp-text);
    }

    h1, h2, h3, .hero-title, .section-title {
        font-family: "Fraunces", serif;
        letter-spacing: -0.03em;
    }

    .block-container {
        max-width: 1180px;
        padding-top: 2.2rem;
        padding-bottom: 2.4rem;
    }

    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #080808, #0e0e0e);
        border-right: 1px solid var(--tp-border);
    }

    .hero-shell {
        background: linear-gradient(180deg, rgba(20,20,20,0.96) 0%, rgba(10,10,10,0.98) 100%);
        color: var(--tp-text);
        border-radius: 30px;
        overflow: hidden;
        box-shadow: 0 24px 60px rgba(0, 0, 0, 0.35);
        border: 1px solid var(--tp-border);
        margin-top: 1.2rem;
        margin-bottom: 1.2rem;
    }

    .hero-grid {
        display: grid;
        grid-template-columns: minmax(0, 1.55fr) minmax(150px, 0.45fr);
        gap: 1.25rem;
        align-items: center;
        padding: 28px 30px;
    }

    .hero-eyebrow {
        display: inline-block;
        padding: 0.35rem 0.7rem;
        border-radius: 999px;
        background: rgba(255, 255, 255, 0.06);
        color: #ffffff;
        font-size: 0.78rem;
        letter-spacing: 0.08em;
        text-transform: uppercase;
        margin-bottom: 0.8rem;
        font-weight: 800;
    }

    .hero-title {
        font-size: 2.45rem;
        line-height: 1;
        margin: 0 0 0.55rem 0;
        color: #ffffff;
    }

    .hero-copy {
        font-size: 1.02rem;
        line-height: 1.68;
        color: rgba(255, 255, 255, 0.82);
        max-width: 60ch;
        margin: 0;
    }

    .hero-badges {
        display: flex;
        flex-wrap: wrap;
        gap: 0.65rem;
        margin-top: 1rem;
    }

    .hero-badge {
        padding: 0.45rem 0.8rem;
        border-radius: 999px;
        border: 1px solid var(--tp-border);
        background: rgba(255, 255, 255, 0.04);
        color: rgba(255, 255, 255, 0.9);
        font-size: 0.82rem;
    }

    .hero-logo {
        display: flex;
        justify-content: center;
        align-items: center;
        background: rgba(255, 255, 255, 0.03);
        border: 1px solid var(--tp-border);
        border-radius: 24px;
        min-height: 190px;
        padding: 1rem;
        max-width: 220px;
        margin-left: auto;
    }

    .hero-logo img {
        width: 100%;
        max-width: 165px;
        display: block;
    }

    .section-card, [data-testid="stMetric"], div[data-testid="stDataFrame"], div[data-testid="stTable"] {
        background: var(--tp-panel);
        border: 1px solid var(--tp-border);
        border-radius: 20px;
        box-shadow: 0 14px 34px rgba(0, 0, 0, 0.24);
        backdrop-filter: blur(10px);
    }

    [data-testid="stMetric"] {
        padding: 16px 18px;
    }

    [data-testid="stMetric"] label {
        color: var(--tp-muted);
    }

    [data-testid="stMetricValue"] {
        color: var(--tp-text);
    }

    [data-testid="stMetricDelta"] {
        color: var(--tp-muted);
    }

    div[data-testid="stButton"] > button {
        width: 100%;
        border-radius: 18px;
        padding: 0.96rem 1rem;
        font-weight: 800;
        border: 1px solid var(--tp-border);
        color: white;
        box-shadow: 0 12px 28px rgba(0, 0, 0, 0.22);
        transition: transform 0.18s ease, box-shadow 0.18s ease, opacity 0.18s ease;
    }

    div[data-testid="stButton"] > button[kind="primary"] {
        background: linear-gradient(135deg, #1f1f1f, #0d0d0d);
    }

    div[data-testid="stButton"] > button[kind="secondary"] {
        background: linear-gradient(135deg, #171717, #0d0d0d);
    }

    div[data-testid="stButton"] > button:hover {
        transform: translateY(-1px);
        box-shadow: 0 16px 34px rgba(0, 0, 0, 0.28);
        opacity: 0.98;
    }

    [data-testid="stDownloadButton"] > button {
        width: 100%;
        border-radius: 18px;
        padding: 0.96rem 1rem;
        font-weight: 800;
        border: 1px solid var(--tp-border);
        color: white;
        background: linear-gradient(135deg, #161616, #090909);
        box-shadow: 0 12px 28px rgba(0, 0, 0, 0.26);
    }

    [data-testid="stTabs"] button {
        font-weight: 700;
        color: var(--tp-muted);
    }

    [data-baseweb="tab-list"] {
        gap: 0.5rem;
    }

    button[role="tab"][aria-selected="true"] {
        background: rgba(255, 255, 255, 0.06) !important;
        border-radius: 999px !important;
        color: #ffffff !important;
    }

    .micro-note {
        color: var(--tp-muted);
        font-size: 0.93rem;
    }

    .stCaption, p, label, .stMarkdown, .stText {
        color: var(--tp-muted);
    }

    .stTextInput input, .stTextArea textarea, .stSelectbox div[data-baseweb="select"] > div {
        background: var(--tp-panel-2) !important;
        color: var(--tp-text) !important;
        border: 1px solid var(--tp-border) !important;
        border-radius: 14px !important;
    }

    .stTextInput input::placeholder, .stTextArea textarea::placeholder {
        color: #7c7c85 !important;
    }

    div[data-testid="stAlert"] {
        background: rgba(255, 255, 255, 0.04);
        border: 1px solid var(--tp-border);
        color: var(--tp-text);
    }

    div[data-testid="stAlert"] p {
        color: var(--tp-text) !important;
    }

    table {
        color: var(--tp-text);
    }

    @media (max-width: 900px) {
        .hero-grid {
            grid-template-columns: 1fr;
        }

        .hero-logo {
            justify-content: flex-start;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Configuracion rapida")
    st.info(PRICE_MODE_LABEL)
    tone = AGENCY_TONE
    brand_copy = get_brand_copy(tone)
    origin = st.text_input("Ciudad de salida (IATA)", value=settings.origin, help="Ejemplo: MEX, GDL, CUN")
    destinations_raw = st.text_area(
        "Destinos (IATA separados por coma)",
        value=",".join(DEFAULT_DESTINATIONS[: settings.max_destinations]),
        height=80,
        help="Ejemplo: CUN, MIA, MAD",
    )
    country = st.text_input("Pais para tendencias (ISO 2)", value=settings.country, help="Ejemplo: MX, ES, CO")
    currency = st.text_input("Moneda", value=os.getenv("TP_CURRENCY", "MXN"))
    st.caption(brand_copy["sidebar_caption"])

    refresh = st.button("Generar recomendacion", width="stretch", type="primary")
    clear_view = st.button("Limpiar vista", width="stretch")

    st.subheader("Sobre precios")
    st.caption("Este MVP muestra precios estimados: historial propio con ajuste comercial si no hay fuente externa.")

hero_logo_html = ""
if logo_data_uri:
    hero_logo_html = (
        '<div class="hero-logo">'
        f'<img src="data:image/png;base64,{logo_data_uri}" alt="Velbel logo" />'
        "</div>"
    )

st.markdown(
    f"""
    <div class="hero-shell">
        <div class="hero-grid">
            <div>
                <div class="hero-eyebrow">Velbel x Travel Pulse</div>
                <div class="hero-title">{brand_copy["hero_title"]}</div>
                <p class="hero-copy">{brand_copy["hero_copy"]}</p>
                <div class="hero-badges">
                    <span class="hero-badge">Señal principal: Google Trends</span>
                    <span class="hero-badge">Respaldo: Wikipedia Pageviews</span>
                    <span class="hero-badge">{brand_copy["hero_badge"]}</span>
                </div>
            </div>
            {hero_logo_html}
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

if clear_view:
    st.session_state.pop("radar", None)
    st.session_state["cleared"] = True
    st.rerun()

should_generate = refresh

if should_generate:
    destinations = parse_destinations(destinations_raw)[: settings.max_destinations]
    origin_code = origin.strip().upper()
    country_code = country.strip().upper()
    currency_code = currency.strip().upper()
    st.session_state["cleared"] = False
    st.info(brand_copy["status_ready"])
    day_key = date.today().isoformat()
    trends_frame = load_trends(str(storage.path), country_code, destinations, settings.daily_query_limit, day_key)
    if trends_frame.empty:
        st.warning(brand_copy["status_empty"])
    frame = build_frame(storage, origin_code, currency_code, destinations, trends_frame)
    st.session_state["radar"] = frame
elif "radar" not in st.session_state:
    frame = pd.DataFrame()
    currency_code = currency.strip().upper()
else:
    frame = st.session_state["radar"]
    currency_code = currency.strip().upper()

if not frame.empty:
    storage.save_snapshot(frame)

recent = storage.recent_snapshots(limit=1200)

used_queries = storage.daily_trend_usage()
remaining_queries = max(settings.daily_query_limit - used_queries, 0)
st.sidebar.caption(
    f"Uso de tendencias hoy: {used_queries} de {settings.daily_query_limit} consultas | Restantes: {remaining_queries}"
)
st.sidebar.caption("El contador se reinicia a medianoche (hora CDMX).")

export_is_excel = Workbook is not None and Font is not None and PatternFill is not None
if export_is_excel:
    report_bytes = build_excel_report(frame, currency_code, tone, recent)
    report_file_name = f"reporte_travel_pulse_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    report_mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
else:
    report_bytes = build_report(frame, currency_code, tone).encode("utf-8")
    report_file_name = f"reporte_travel_pulse_{datetime.now().strftime('%Y%m%d_%H%M')}.txt"
    report_mime = "text/plain"

action_left, action_right = st.columns([3, 1.2])
with action_left:
    st.markdown(f"<p class='micro-note'>{brand_copy['hero_subtitle']} | {PRICE_MODE_LABEL}</p>", unsafe_allow_html=True)
with action_right:
    st.download_button(
        label=brand_copy["export_label"],
        data=report_bytes,
        file_name=report_file_name,
        mime=report_mime,
        width="stretch",
    )

st.markdown("<div style='height: 0.35rem;'></div>", unsafe_allow_html=True)
st.caption("El nivel de precio indica si la temporada luce barata, media o cara para ese destino.")

top_cols = st.columns(4)
if not frame.empty:
    top_cols[0].metric(brand_copy["metrics"]["destination"], frame.iloc[0]["Nombre"])
    top_cols[1].metric(brand_copy["metrics"]["score"], f"{frame.iloc[0]['OportunidadScore']:.1f}")
    top_cols[2].metric(brand_copy["metrics"]["trend"], frame.iloc[0]["Oportunidad"])
    top_cols[3].metric(
        brand_copy["metrics"]["price"],
        frame.iloc[0]["NivelPrecio"],
        delta=frame.iloc[0]["FuentePrecio"],
    )
else:
    top_cols[0].metric(brand_copy["metrics"]["destination"], "Sin datos")
    top_cols[1].metric(brand_copy["metrics"]["score"], "0")
    top_cols[2].metric(brand_copy["metrics"]["trend"], "Sin datos")
    top_cols[3].metric(brand_copy["metrics"]["price"], "Sin datos", delta="Sin contexto")

active_section = st.radio(
    "Seccion",
    ["Oportunidades", "Calendario", "Historial", "Contenido IG"],
    horizontal=True,
    label_visibility="collapsed",
    key="active_section",
)

if active_section == "Oportunidades":
    st.subheader("Oportunidades de hoy")
    st.caption(brand_copy["opportunities_caption"])
    sources = [value for value in frame.get("FuenteTendencia", pd.Series(dtype=str)).fillna("Sin datos").unique().tolist() if value]
    if len(sources) == 1 and sources[0] == "Google Trends":
        st.success("Fuente de tendencia: Google Trends")
    elif len(sources) == 1 and sources[0] == "Wikipedia Pageviews":
        st.info("Fuente de tendencia: Wikipedia Pageviews")
    elif len(sources) == 1 and sources[0] == "Sin datos":
        st.warning("Fuente de tendencia: Sin datos")
    else:
        st.info("Fuente de tendencia: Mixto")

    display_cols = [
        "Nombre",
        "Destino",
        "NivelPrecio",
        "FuentePrecio",
        "TendenciaScore",
        "FuenteTendencia",
        "Oportunidad",
        "OportunidadScore",
    ]
    display_frame = frame.reindex(columns=display_cols).rename(
        columns={
            "Nombre": "Destino",
            "Destino": "Codigo",
            "NivelPrecio": "Nivel de precio",
            "FuentePrecio": "Fuente precio",
            "TendenciaScore": "Interes",
            "FuenteTendencia": "Fuente",
            "Oportunidad": "Prioridad",
            "OportunidadScore": "Score",
        }
    )
    st.dataframe(display_frame, width="stretch", hide_index=True)

    if not frame.empty and "Nombre" in frame.columns and "OportunidadScore" in frame.columns:
        st.subheader("Vista rapida")
        fig = px.bar(
            frame,
            x="Nombre",
            y="OportunidadScore",
            color="Oportunidad",
            title="Indice de oportunidad por destino",
            color_discrete_map={
                "ALTA": "#176c38",
                "MEDIA": "#2f8e52",
                "BAJA": "#8db89a",
            },
        )
        fig.update_layout(
            plot_bgcolor="rgba(255,255,255,0)",
            paper_bgcolor="rgba(255,255,255,0)",
            font=dict(family="Manrope, sans-serif", color="#f5f5f5"),
            title_font=dict(family="Fraunces, serif", size=22),
        )
        fig.update_xaxes(title=None, color="#c7c7cc", gridcolor="rgba(255,255,255,0.08)")
        fig.update_yaxes(title="Score", color="#c7c7cc", gridcolor="rgba(255,255,255,0.08)")
        st.plotly_chart(fig, width="stretch")

elif active_section == "Calendario":
    st.subheader("Calendario de promocion")
    st.caption(brand_copy["calendar_caption"])
    if not frame.empty:
        cal = build_promo_calendar(frame, recent, months_ahead=6)
        st.dataframe(cal, width="stretch", hide_index=True)
    else:
        st.caption("Aun no hay datos para generar calendario.")

elif active_section == "Historial":
    st.subheader(brand_copy["history_title"])
    recent = storage.recent_snapshots()
    if not recent.empty:
        st.dataframe(recent, width="stretch")
    else:
        st.caption("Aun no hay snapshots guardados.")

elif active_section == "Contenido IG":
    st.subheader("Idea de contenido para Instagram")
    st.caption("Exporta un carrusel listo para editar con el resumen comercial del dia.")

    if frame.empty:
        st.info("Genera una recomendacion para armar el contenido del carrusel.")
    else:
        top = frame.iloc[0]
        hero_title = f"Destino top hoy: {top['Nombre']}"
        hero_subtitle = "Recomendacion comercial lista para presentar"
        score_text = f"Score comercial: {top['OportunidadScore']:.1f} ({top['Oportunidad']})"
        trend_text = f"Interes reciente: {top['TendenciaScore']:.1f}"
        price_text = f"Nivel de precio: {top['NivelPrecio']}"
        source_text = f"Contexto: {top['FuenteTendencia']} + {top['FuentePrecio']}"
        cta_text = "Agenda una asesoria y asegura tu lugar hoy"

        html_carousel = f"""<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Carrusel Travel Pulse</title>
<style>
    :root {{
        --bg: #0b0b0b;
        --card: #141414;
        --accent: #1f6f3b;
        --text: #f5f5f5;
        --muted: #b5b5b5;
    }}
    body {{
        margin: 0;
        font-family: "Manrope", Arial, sans-serif;
        background: var(--bg);
        color: var(--text);
    }}
    .page {{
        max-width: 1080px;
        margin: 0 auto;
        padding: 32px;
        display: grid;
        gap: 24px;
    }}
    .slide {{
        background: linear-gradient(180deg, rgba(20,20,20,0.95), rgba(10,10,10,0.95));
        border-radius: 28px;
        padding: 42px;
        min-height: 1080px;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        border: 1px solid rgba(255,255,255,0.08);
    }}
    .tag {{
        display: inline-flex;
        padding: 8px 14px;
        border-radius: 999px;
        font-weight: 700;
        font-size: 14px;
        background: rgba(255,255,255,0.08);
    }}
    h1 {{
        font-size: 64px;
        margin: 18px 0 12px;
        line-height: 1.05;
    }}
    h2 {{
        font-size: 48px;
        margin: 0 0 12px;
    }}
    p {{
        font-size: 26px;
        margin: 0 0 14px;
        color: var(--muted);
    }}
    .metric {{
        display: flex;
        justify-content: space-between;
        font-size: 28px;
        padding: 14px 0;
        border-bottom: 1px solid rgba(255,255,255,0.08);
    }}
    .cta {{
        background: var(--accent);
        padding: 18px 24px;
        border-radius: 18px;
        font-size: 28px;
        text-align: center;
        font-weight: 700;
    }}
    .footer {{
        font-size: 20px;
        color: var(--muted);
    }}
</style>
</head>
<body>
    <div class="page">
        <section class="slide">
            <div>
                <span class="tag">Travel Pulse</span>
                <h1>{hero_title}</h1>
                <p>{hero_subtitle}</p>
            </div>
            <div class="footer">Fuente: tendencias y precios estimados</div>
        </section>
        <section class="slide">
            <div>
                <span class="tag">Insight clave</span>
                <h2>Por que moverlo ahora</h2>
                <div class="metric"><span>{score_text}</span></div>
                <div class="metric"><span>{trend_text}</span></div>
                <div class="metric"><span>{price_text}</span></div>
                <div class="metric"><span>{source_text}</span></div>
            </div>
            <div class="footer">Recomendacion para equipos comerciales</div>
        </section>
        <section class="slide">
            <div>
                <span class="tag">Accion sugerida</span>
                <h2>Convierte la oportunidad en venta</h2>
                <p>Abre pauta con urgencia, refuerza valor y asegura disponibilidad.</p>
            </div>
            <div class="cta">{cta_text}</div>
        </section>
    </div>
</body>
</html>
"""

        st.download_button(
            label="Exportar carrusel HTML",
            data=html_carousel.encode("utf-8"),
            file_name=f"carrusel_ig_travel_pulse_{datetime.now().strftime('%Y%m%d_%H%M')}.html",
            mime="text/html",
            width="stretch",
        )
        st.caption("Tip: abre el HTML en tu navegador y captura cada slide (1080x1080).")

        st.markdown("---")
        st.subheader("Idea rapida con IA (Groq)")
        if not GROQ_API_KEY:
            st.warning("Para usar Groq, agrega GROQ_API_KEY en tu entorno.")
        else:
            st.caption(f"Modelo activo: {GROQ_MODEL}")
            st.info(
                "Groq tiene plan Free de $0 para empezar. Los límites exactos dependen del modelo y de tu organización; "
                "puedes revisarlos en Settings > Limits dentro de GroqCloud."
            )
            groq_limits = groq_limit_rows(GROQ_MODEL)
            if groq_limits:
                st.dataframe(pd.DataFrame(groq_limits), width="stretch", hide_index=True)
            else:
                st.caption(
                    "Tu modelo actual no aparece en la tabla pública que consultamos. Revisa Settings > Limits para ver el límite exacto."
                )
            if st.button("Generar idea y hashtags", width="stretch"):
                payload = {
                    "destino": top["Nombre"],
                    "score": f"{top['OportunidadScore']:.1f}",
                    "tendencia": str(top["Oportunidad"]),
                    "precio": str(top["NivelPrecio"]),
                    "fuente": f"{top['FuenteTendencia']} + {top['FuentePrecio']}",
                }
                result = generate_ig_idea_with_groq(payload)
                st.session_state["ig_groq_result"] = result

            saved_result = st.session_state.get("ig_groq_result", {})
            if saved_result.get("note"):
                st.warning(saved_result["note"])
            if saved_result.get("error"):
                st.error(saved_result["error"])
            elif saved_result:
                st.text_area("Idea sugerida", value=saved_result.get("idea", ""), height=140)
                st.text_area("Hashtags sugeridos", value=saved_result.get("hashtags", ""), height=120)
