# Travel Pulse MVP

## Ejecutar

1. Crea un `.env` basado en `.env.example`.
2. Instala dependencias:
   - `pip install -r requirements.txt`
3. Corre la app:
   - `streamlit run app.py`

## Limites
- Usa pocos destinos para no agotar cuota de Trends y Wikipedia.
- El MVP consulta una ventana fija de viaje (configurable por env vars).
- Si Google Trends falla, el sistema usa Wikipedia Pageviews como respaldo (proxy de interes).
- El contador diario de consultas se controla con `TP_DAILY_QUERY_LIMIT`.
