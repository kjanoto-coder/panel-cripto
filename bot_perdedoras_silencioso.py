#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT PERDEDORAS SILENCIOSO (V2 - PUENTE EXCEL AUTÓNOMO)
======================================================
- Mantiene la caza en vivo de perdedoras Binance Spot + favoritas ASSETS_DB.
- NO exige HISTORIAL_PERDEDORAS_DIARIO.xlsx previo: si no existe, inicia
  desde cero y genera/actualiza el historial y PERDEDORAS_BINANCE_MAESTRO.xlsx.
- Envío estricto a TOPIC_ID_PERDEDORAS.
"""

import html
import io
import json
import os
import re
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Optional, Tuple
import requests

try:
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, Reference
    from openpyxl.formatting.rule import CellIsRule
    HAS_EXCEL = True
except ImportError:
    HAS_EXCEL = False

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False

# =====================================================================
# 1. CONFIGURACIÓN AISLADA (EXCLUSIVO PARA TOPIC_ID_PERDEDORAS)
# =====================================================================
TELEGRAM_BOT_TOKEN = (
    os.getenv("TELEGRAM_BOT_TOKEN")
    or os.getenv("TELEGRAM_TOKEN")
    or "TU_BOT_TOKEN_AQUI"
).strip()

CHAT_ID_GROUP = os.getenv("CHAT_ID", "").strip()
CHAT_ID_FALLBACK = os.getenv("TELEGRAM_CHAT_ID", "").strip()
TOPIC_ID_PERDEDORAS = os.getenv("TOPIC_ID_PERDEDORAS", "").strip()

BASE_URL_NETLIFY = os.getenv(
    "BASE_URL_NETLIFY",
    "https://gregarious-frangollo-0346c5.netlify.app",
).strip()

CAPITAL_REFERENCIA_USD = float(os.getenv("CAPITAL_REFERENCIA_USD", "2000.0"))
COOLDOWN_MINUTES = int(os.getenv("COOLDOWN_MINUTES", "15"))
LIVE_STEP_DROP_PCT = float(os.getenv("LIVE_STEP_DROP_PCT", "1.0"))
LIVE_TICK_DROP_PCT = float(os.getenv("LIVE_TICK_DROP_PCT", "0.7"))
STATE_FILE = Path(os.getenv("STATE_FILE", "perdedoras_silenciosas.json"))
ALERT_ON_RECHAZO = os.getenv("ALERT_ON_RECHAZO", "false").lower() == "true"

# Archivos Excel de salida (se crean desde cero si no existen)
HIST_EXCEL_PATH = Path(os.getenv("HIST_EXCEL_PATH", "HISTORIAL_PERDEDORAS_DIARIO.xlsx"))
MAESTRO_EXCEL_PATH = Path(os.getenv("MAESTRO_EXCEL_PATH", "PERDEDORAS_BINANCE_MAESTRO.xlsx"))
EXPORT_EXCEL_ENABLED = os.getenv("EXPORT_EXCEL_ENABLED", "true").lower() == "true"

# Parámetros del Bloque 1: Caída en tiempo real Binance
TOP_MKT_LOSERS = int(os.getenv("TOP_MKT_LOSERS", "10"))
MIN_VOL_MKT_LOSERS = float(os.getenv("MIN_VOL_MKT_LOSERS", "1000000"))

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD",
    "BRL", "ARS", "TRY", "BUSD", "USD1", "AEUR", "EURI", "USDE", "RLUSD",
    "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
}

BINANCE_ENDPOINTS = [
    "https://data-api.binance.vision",
    "https://api.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api3.binance.com",
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    "Accept": "application/json",
}

COLS_HIST = ["Fecha", "Hora", "Moneda", "Par", "Precio ($)", "Cambio (%)", "Origen"]

# =====================================================================
# 2. BASE DE CONOCIMIENTO (FAVORITAS AUDITADAS EN SPOT)
# =====================================================================
ASSETS_DB: Dict[str, dict] = {
    "JSTUSDT": {"group": "ESTRUCTURAL", "allocation": "30% - 35%", "profile": "Tendencia alcista sólida", "dip_targets": [0.1430, 0.1425], "min_drop_pct": 3.0, "tech": "Estructura 1d constructiva y soporte defensivo en 0,1425–0,1430.", "risk": "Toma de ganancias tras tramos extendidos o pérdida de 0,1425."},
    "MAGICUSDT": {"group": "ESTRUCTURAL", "allocation": "25% - 30%", "profile": "Rebote con flujo spot positivo", "dip_targets": [0.0659, 0.0640], "min_drop_pct": 3.5, "tech": "Reacción técnica apoyada cerca de MA(99) (0,0659) y sin desbloqueos inminentes.", "risk": "Que el rebote pierda volumen y vuelva a testear la zona de MA(99)."},
    "BNBUSDT": {"group": "ESTRUCTURAL", "allocation": "20% - 25%", "profile": "Alta liquidez y soporte defendido", "dip_targets": [510.0, 503.75], "min_drop_pct": 3.0, "tech": "Alta liquidez y rebote desde sobreventa sobre soporte estructural.", "risk": "Resistencia superior y salidas puntuales de grandes tenedores."},
    "PLUMEUSDT": {"group": "ESTRUCTURAL", "allocation": "20% - 25%", "profile": "Rebote fuerte con desbloqueo próximo", "dip_targets": [0.0104, 0.0102], "min_drop_pct": 4.0, "tech": "Rebote sólido desde soporte con entradas spot.", "risk": "Presión por agenda de desbloqueos."},
    "RSRUSDT": {"group": "ESTRUCTURAL", "allocation": "20% - 25%", "profile": "Rebote limpio sujeto a agenda", "dip_targets": [0.00122, 0.00118], "min_drop_pct": 4.0, "tech": "Estructura limpia en 15m tras reacción de corto plazo.", "risk": "Eventos o desbloqueos programados."},

    "ZECUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Alta liquidez en rebote desde sobreventa", "dip_targets": [778.0, 764.0], "min_drop_pct": 4.0, "tech": "Liquidez alta y reacción desde zona de sobreventa.", "risk": "Vigilar retrocesos por RSI alto en temporalidades cortas."},
    "ZAMAUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Fortaleza relativa y narrativa FHE (solo retroceso)", "dip_targets": [0.0585, 0.0576], "min_drop_pct": 4.0, "tech": "Buena fortaleza relativa; vigilar retroceso a soportes.", "risk": "Oferta bloqueada y alta concentración en pools."},
    "MMTUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Alta volatilidad / retroceso en observación", "dip_targets": [], "min_drop_pct": 5.0, "tech": "Movimiento amplio; buscar piso claro antes de entrar.", "risk": "Alta volatilidad y oferta bloqueada."},
    "ASTERUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Rebote con recompras y fricción", "dip_targets": [], "min_drop_pct": 4.5, "tech": "Reacción apoyada en recompras con presión vendedora intermitente.", "risk": "Salidas spot y riesgos operativos."},
    "ONDOUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Alta liquidez con flujo vendedor", "dip_targets": [], "min_drop_pct": 4.0, "tech": "Gran liquidez spot; esperar freno de ventas en soporte.", "risk": "Salidas de corto plazo y oferta bloqueada."},
    "ADAUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Rebote desde sobreventa extrema", "dip_targets": [0.1410, 0.1400], "min_drop_pct": 4.0, "tech": "Fuerte liquidez y reacción desde zonas de sobreventa.", "risk": "Pérdida de soporte clave con salidas netas."},
    "HBARUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Rebote técnico en tendencia débil", "dip_targets": [0.0505, 0.0495], "min_drop_pct": 4.5, "tech": "Rebote técnico sobre piso de corto plazo.", "risk": "Estructura de fondo frágil si pierde soporte."},
    "PENGUUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Rebote técnico en zona baja", "dip_targets": [0.00415, 0.004141], "min_drop_pct": 4.5, "tech": "Reacción desde sobreventa en zona baja.", "risk": "Rotación de liquidez fuera de memes."},
    "GRTUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Acumulación leve sin desbloqueos", "dip_targets": [], "min_drop_pct": 4.5, "tech": "Acumulación moderada cerca de mínimos locales.", "risk": "Precio todavía bajo medias superiores."},
    "RESOLVUSDT": {"group": "TACTICA_PUENTE", "allocation": "15% - 20%", "profile": "Reacción en mínimos con evento cerca", "dip_targets": [], "min_drop_pct": 5.0, "tech": "Rebote de corto plazo en zona baja.", "risk": "Liquidez acotada y agenda de desbloqueos."},

    "HOTUSDT": {"group": "CAZA_REBOTE", "allocation": "10% - 15%", "profile": "Rebote con flujo spot", "dip_targets": [0.000339, 0.000331], "min_drop_pct": 5.0, "tech": "Reacción sobre medias intradía con entradas spot.", "risk": "Concentración moderada."},
    "JUPUSDT": {"group": "CAZA_REBOTE", "allocation": "10% - 15%", "profile": "Ingresos activos con desbloqueo cercano", "dip_targets": [0.2065, 0.2000], "min_drop_pct": 5.0, "tech": "Rebote desde zona de soporte con ingresos activos.", "risk": "Oferta bloqueada y desbloqueos programados."},
    "ALGOUSDT": {"group": "CAZA_REBOTE", "allocation": "10% - 15%", "profile": "Rebote corto en estructura bajista", "dip_targets": [0.0715, 0.0712], "min_drop_pct": 5.0, "tech": "Reacción técnica de corto plazo en piso.", "risk": "Tendencia diaria aún débil."},
    "LUMIAUSDT": {"group": "CAZA_REBOTE", "allocation": "10% - 15%", "profile": "Rebote técnico con liquidez moderada", "dip_targets": [], "min_drop_pct": 5.5, "tech": "Rebote técnico tras movimientos previos.", "risk": "Profundidad de mercado acotada."},
    "HYPEUSDT": {"group": "CAZA_REBOTE", "allocation": "5% - 10%", "profile": "Alta liquidez con corrección activa", "dip_targets": [56.0, 55.80], "min_drop_pct": 5.0, "tech": "Rebote técnico desde zona de sobreventa con alta liquidez.", "risk": "Salidas de capital y ruido regulatorio."},
    "RIFUSDT": {"group": "CAZA_REBOTE", "allocation": "5% - 10%", "profile": "Rebote técnico de corto plazo", "dip_targets": [0.0450, 0.0449], "min_drop_pct": 5.5, "tech": "Rebote desde RSI bajo en zona de soporte.", "risk": "Volumen horario moderado."},
    "PUMPUSDT": {"group": "CAZA_REBOTE", "allocation": "5% - 10%", "profile": "Rebote corto de alta volatilidad", "dip_targets": [], "min_drop_pct": 6.0, "tech": "Rebote rápido desde sobreventa.", "risk": "Alta volatilidad y salidas vendedoras."},
    "LUNCUSDT": {"group": "CAZA_REBOTE", "allocation": "5% - 10%", "profile": "Operativa táctica puntual", "dip_targets": [], "min_drop_pct": 6.0, "tech": "Reacción táctica de corto plazo.", "risk": "Alta volatilidad especulativa."},
    "EDENUSDT": {"group": "CAZA_REBOTE", "allocation": "5% - 10%", "profile": "Rebote frágil en observación", "dip_targets": [], "min_drop_pct": 5.5, "tech": "Reacción corta desde sobreventa.", "risk": "Presión vendedora y oferta bloqueada."},

    "MANTRAUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Mínimos y dilución", "tech": "Estructura bajista extendida.", "risk": "Mínimos bajos, salidas y dilución."},
    "TNSRUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Mínimos", "tech": "Sin demanda sostenida.", "risk": "Caída pronunciada y baja concentración."},
    "MITOUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / En observación", "tech": "Presión vendedora bajo medias.", "risk": "Etiqueta de observación y desbloqueos."},
    "OPENUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Mínimos y bloqueo", "tech": "Debilidad en zona baja.", "risk": "Alta oferta bloqueada."},
    "ALLOUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Salidas y baja liquidez", "tech": "Rebotes débiles.", "risk": "Salidas y baja liquidez."},
    "BICOUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Ruptura de mínimos", "tech": "Sin recuperación confirmada.", "risk": "Pérdida de piso."},
    "KAITOUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Mínimos y bloqueo", "tech": "Momentum negativo.", "risk": "Oferta bloqueada y salidas."},
    "BONKUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Mínimos", "tech": "Presión vendedora persistente.", "risk": "Salidas netas."},
    "TUTUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Debilidad técnica", "tech": "Bajo medias móviles.", "risk": "Salidas de flujo."},
    "ACEUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Salidas y dilución", "tech": "Distribución continua.", "risk": "Salidas y dilución."},
    "GIGGLEUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Salidas pico", "tech": "Rechazo bajo MA(99).", "risk": "Salidas de capital."},
    "OGUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Desbloqueo", "tech": "Presión cerca de mínimos.", "risk": "Desbloqueo y baja capitalización."},
    "MOVRUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Liquidez deprimida", "tech": "Goteo bajista.", "risk": "Baja liquidez."},
    "APEUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Nuevos mínimos", "tech": "Ruptura de soportes.", "risk": "Bajo volumen."},
    "HEIUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / En supervisión", "tech": "Poca profundidad.", "risk": "Etiqueta de supervisión."},
    "NEIROUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Rebote débil", "tech": "Sin fuerza sobre medias.", "risk": "Salidas y momentum débil."},
    "COTIUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Golpe fundamental", "tech": "Deterioro por noticias.", "risk": "Salidas de flujo."},
    "SAGAUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Cerca de mínimos", "tech": "Pérdida de nivel clave.", "risk": "Presión vendedora."},
    "OPNUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Oferta bloqueada", "tech": "Cerca de mínimos.", "risk": "Alta oferta bloqueada."},
    "SLPUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Inflación", "tech": "Tendencia bajista de fondo.", "risk": "Emisión inflacionaria."},
    "GNSUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Riesgo de listado", "tech": "Baja liquidez.", "risk": "Riesgo de monitoreo/listado."},
    "HUMAUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Desbloqueo", "tech": "Salidas previas a unlock.", "risk": "Desbloqueo relevante."},
    "BEAMXUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Salidas persistentes", "tech": "Flujo neto vendedor.", "risk": "Presión vendedora."},
    "TLMUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Cerca de mínimos", "tech": "Deslizamiento bajista.", "risk": "Soporte débil."},
    "WLFIUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Salidas fuertes", "tech": "Distribución en zona baja.", "risk": "Salidas y desbloqueos."},
    "LSKUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Dilución", "tech": "Goteo de oferta.", "risk": "Fricción y desbloqueos."},
    "HOMEUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Desbloqueo y mínimos", "tech": "Liquidez baja.", "risk": "Desbloqueo cercano."},
    "HEMIUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Desbloqueo", "tech": "Estructura débil.", "risk": "Oferta bloqueada y unlock."},
    "ALTUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Unlock", "tech": "Ventas anticipadas.", "risk": "Desbloqueo cercano."},
    "GALAUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Salidas continuas", "tech": "Goteo en mínimos.", "risk": "Salidas netas."},
    "TUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Tendencia 1d bajista", "tech": "Baja liquidez.", "risk": "Pendiente diaria negativa."},
    "QIUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Riesgo de plataforma", "tech": "Poca profundidad.", "risk": "Etiqueta de monitoreo."},
    "XAIUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Emisión lineal", "tech": "Dilución diaria.", "risk": "Mínimos y bajo volumen."},
    "JASMYUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Presión por listado", "tech": "Ventas en zona baja.", "risk": "Fricción de listado."},
    "TOWNSUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Mínimos y bloqueo", "tech": "Debilidad técnica.", "risk": "Alta oferta bloqueada."},
    "DGBUSDT": {"group": "DESCARTADA", "allocation": "0% - 5%", "profile": "No apta / Iliquidez", "tech": "Sin reacción en 15m.", "risk": "Liquidez muy baja."},
}

# =====================================================================
# 3. CONSULTAS DE MERCADO, FIBONACCI E INDICADORES
# =====================================================================
def es_par_spot_limpio(symbol: str) -> bool:
    if not symbol.endswith("USDT"):
        return False
    base = symbol[:-4]
    if not base or base in EXCL_BASE:
        return False
    if not re.match(r"^[A-Z0-9]+$", base):
        return False
    if base.endswith("B"):
        return False
    if any(tag in base for tag in ("UP", "DOWN", "BULL", "BEAR")):
        return False
    return True


def fetch_json_debug(url: str, params: Optional[dict] = None) -> Tuple[Optional[dict | list], Optional[str]]:
    try:
        resp = requests.get(url, params=params, headers=HEADERS, timeout=12)
        if resp.status_code == 200:
            return resp.json(), None
        return None, f"HTTP {resp.status_code}: {resp.text[:140]}"
    except requests.RequestException as exc:
        return None, f"EXC {type(exc).__name__}: {exc}"


def get_24h_tickers() -> Tuple[Dict[str, dict], str]:
    for base in BINANCE_ENDPOINTS:
        data, _ = fetch_json_debug(f"{base}/api/v3/ticker/24hr")
        if isinstance(data, list) and len(data) > 0:
            print(f"[OK] Tickers 24h obtenidos desde {base} ({len(data)} pares).")
            return ({item["symbol"]: item for item in data if "symbol" in item}, "BINANCE")
    return {}, "NONE"


def seleccionar_perdedoras_binance_en_vivo(tickers: Dict[str, dict]) -> Dict[str, dict]:
    candidatos = []
    for sym, t in tickers.items():
        if sym in ASSETS_DB or not es_par_spot_limpio(sym):
            continue
        try:
            precio = float(t.get("lastPrice", 0))
            pct_24h = float(t.get("priceChangePercent", 0))
            vol_24h = float(t.get("quoteVolume", 0))
            if precio > 0 and pct_24h <= -3.0 and vol_24h >= MIN_VOL_MKT_LOSERS:
                candidatos.append((sym, pct_24h, vol_24h))
        except Exception:
            continue

    candidatos.sort(key=lambda x: x[1])
    bloque_binance: Dict[str, dict] = {}
    for sym, pct_24h, vol_24h in candidatos[:TOP_MKT_LOSERS]:
        bloque_binance[sym] = {
            "group": "RADAR_BINANCE",
            "allocation": "10% - 15%",
            "profile": f"Caída Binance Spot ({pct_24h:+.1f}% | Vol ${vol_24h/1e6:.1f}M)",
            "dip_targets": [],
            "min_drop_pct": 3.0,
            "tech": "Caída activa en radar Binance Spot; evaluando piso Fibonacci y rebote técnico.",
            "risk": "Validar soporte Fibonacci 0.618/0.786 y volumen antes de entrar.",
        }
    return bloque_binance


def get_klines(symbol: str, interval: str, limit: int = 120) -> List[dict]:
    for base in BINANCE_ENDPOINTS:
        raw, _ = fetch_json_debug(f"{base}/api/v3/klines", params={"symbol": symbol, "interval": interval, "limit": limit})
        if isinstance(raw, list) and len(raw) > 0:
            return [{"open": float(k[1]), "high": float(k[2]), "low": float(k[3]), "close": float(k[4]), "quote_vol": float(k[7])} for k in raw]
    return []


def calc_ema(values: List[float], period: int) -> Optional[float]:
    if len(values) < period:
        return None
    k = 2.0 / (period + 1)
    val = sum(values[:period]) / period
    for p in values[period:]:
        val = p * k + val * (1.0 - k)
    return val


def calc_rsi(values: List[float], period: int = 6) -> Optional[float]:
    if len(values) <= period:
        return None
    gains, losses = [], []
    for i in range(1, len(values)):
        diff = values[i] - values[i - 1]
        gains.append(max(diff, 0.0))
        losses.append(max(-diff, 0.0))
    avg_g = sum(gains[:period]) / period
    avg_l = sum(losses[:period]) / period
    for i in range(period, len(gains)):
        avg_g = (avg_g * (period - 1) + gains[i]) / period
        avg_l = (avg_l * (period - 1) + losses[i]) / period
    if avg_l == 0:
        return 100.0
    return 100.0 - (100.0 / (1.0 + (avg_g / avg_l)))


def calc_fibonacci_rebote(k4h: List[dict], price: float) -> dict:
    if len(k4h) < 15:
        return {"ok": False}
    swing_high = max(x["high"] for x in k4h)
    swing_low = min(x["low"] for x in k4h)
    rango = swing_high - swing_low
    if rango <= 0 or price <= 0:
        return {"ok": False}
    ratio = (swing_high - price) / rango
    en_piso_dorado = (0.58 <= ratio <= 0.66)
    en_soporte_profundo = (0.74 <= ratio <= 0.83)
    perforo_swing = (ratio > 0.96)
    estado_fib = (
        f"🟢 Piso Dorado Fib 0.618 ({ratio:.2f})" if en_piso_dorado
        else f"🟢 Soporte Profundo Fib 0.786 ({ratio:.2f})" if en_soporte_profundo
        else f"🔴 Perforando Mínimo Fib ({ratio:.2f})" if perforo_swing
        else f"🟡 Retroceso Intermedio Fib ({ratio:.2f})"
    )
    return {
        "ok": True,
        "ratio": round(ratio, 3),
        "estado_fib": estado_fib,
        "en_piso_dorado": en_piso_dorado,
        "en_soporte_profundo": en_soporte_profundo,
        "perforo_swing": perforo_swing,
        "fib_382": swing_high - (rango * 0.382),
        "fib_618": swing_high - (rango * 0.618),
        "fib_786": swing_high - (rango * 0.786),
    }


def estimar_ganancia_rebote_usd(price: float, open_price: float, recent_high: float, fib_info: dict, prob: int, capital_usd: float) -> Tuple[float, float, str]:
    if price <= 0:
        return 0.0, 0.0, "N/A"
    objetivo_precio, etiqueta_obj = None, "Rebote Técnico"
    if fib_info.get("ok") and fib_info.get("fib_382", 0) > price * 1.015:
        objetivo_precio, etiqueta_obj = float(fib_info["fib_382"]), "Fib 0.382"
    elif open_price > price * 1.015:
        objetivo_precio, etiqueta_obj = float(open_price), "Base 0%"
    elif recent_high > price * 1.015:
        objetivo_precio, etiqueta_obj = price + ((recent_high - price) * 0.45), "45% Pico 12h"
    rebote_pct = max(2.5, min(25.0, ((objetivo_precio - price) / price) * 100.0)) if (objetivo_precio and objetivo_precio > price) else round(4.0 + (prob / 20.0), 2)
    return round(rebote_pct, 2), round(capital_usd * (rebote_pct / 100.0), 2), etiqueta_obj


def fmt(p: float) -> str:
    if p >= 100:
        return f"{p:,.2f}"
    if p >= 1:
        return f"{p:.4f}"
    if p >= 0.01:
        return f"{p:.5f}"
    if p >= 0.0001:
        return f"{p:.6f}"
    return f"{p:.8f}"


# =====================================================================
# 4. SCORING Y EVALUACIÓN
# =====================================================================
def compute_rebound_scoring(group: str, price: float, vol_24h: float, rsi6_15: Optional[float], ema99_1d: Optional[float], hit_target: bool, fib_info: dict, drop_live_pct: float) -> Tuple[str, str, int, int, str]:
    base_map = {"ESTRUCTURAL": 64, "TACTICA_PUENTE": 50, "RADAR_BINANCE": 48, "CAZA_REBOTE": 40, "DESCARTADA": 12}
    score = base_map.get(group, 30)
    if rsi6_15 is not None:
        score += 16 if rsi6_15 < 15 else 11 if rsi6_15 < 30 else 5 if rsi6_15 < 45 else -12 if rsi6_15 > 75 else 0
    if hit_target:
        score += 10
    if drop_live_pct >= 1.5 and group != "DESCARTADA":
        score += 4
    if fib_info.get("ok"):
        score += 12 if fib_info.get("en_piso_dorado") else 10 if fib_info.get("en_soporte_profundo") else -8 if fib_info.get("perforo_swing") else 0
    if ema99_1d is not None and ema99_1d > 0:
        dist_1d = (price - ema99_1d) / ema99_1d
        score += 6 if dist_1d >= -0.03 else -5 if dist_1d < -0.25 else 0
    score += 5 if vol_24h >= 10_000_000 else -6 if vol_24h < 500_000 else 0

    prob = max(5, min(28, score)) if group == "DESCARTADA" else max(20, min(95, score))
    if group == "DESCARTADA" or prob < 35:
        verdict, light, color_order, block = "RECHAZO", "🔴", 0, "🟥"
    elif prob >= 65:
        verdict, light, color_order, block = "COMPRA", "🟢", 2, "🟩"
    else:
        verdict, light, color_order, block = "PRECAUCIÓN", "🟡", 1, "🟨"
    filled = max(1, min(5, round(prob / 20)))
    return verdict, light, color_order, prob, (block * filled) + ("⬜" * (5 - filled))


def evaluate_symbol(symbol: str, cfg: dict, ticker: dict, source: str, prev_entry: dict, bloque_nombre: str) -> Optional[dict]:
    group = cfg["group"]
    base_coin = symbol.replace("USDT", "")
    price = float(ticker["lastPrice"])
    open_price = float(ticker.get("openPrice") or price)
    pct_24h = float(ticker["priceChangePercent"])
    vol_24h = float(ticker["quoteVolume"])

    prev_price = float(prev_entry.get("last_price") or 0.0)
    last_alert_price = float(prev_entry.get("last_alert_price") or 0.0)
    drop_live_pct = ((prev_price - price) / prev_price * 100.0) if prev_price > 0 and price < prev_price else 0.0
    drop_since_alert_pct = ((last_alert_price - price) / last_alert_price * 100.0) if last_alert_price > 0 and price < last_alert_price else 0.0

    k15 = get_klines(symbol, "15m", limit=120) if source == "BINANCE" else []
    k4h = get_klines(symbol, "4h", limit=48) if source == "BINANCE" else []
    k1d = get_klines(symbol, "1d", limit=100) if source == "BINANCE" else []
    has_klines = len(k15) >= 30 and len(k1d) >= 20

    c15 = [x["close"] for x in k15] if has_klines else []
    h15_12h = [x["high"] for x in k15[-48:]] if has_klines else []
    l15_12h = [x["low"] for x in k15[-48:]] if has_klines else []
    c1d = [x["close"] for x in k1d] if has_klines else []

    rsi6_15 = calc_rsi(c15, 6) if has_klines else None
    ema99_1d = calc_ema(c1d, 99) if has_klines else None
    fib_info = calc_fibonacci_rebote(k4h, price) if len(k4h) >= 15 else {"ok": False}

    recent_high = max(h15_12h) if h15_12h else price
    drop_from_12h_high = ((recent_high - price) / recent_high * 100.0) if (has_klines and recent_high > 0) else 0.0
    last_15m_chg = ((price - k15[-1]["open"]) / k15[-1]["open"]) * 100.0 if (len(k15) >= 2 and k15[-1]["open"] > 0) else 0.0

    targets = list(cfg.get("dip_targets", []))
    if not targets and fib_info.get("ok"):
        targets = [round(fib_info["fib_618"], 8), round(fib_info["fib_786"], 8)]

    min_drop = float(cfg.get("min_drop_pct", 3.5))
    matched_target = min([t for t in targets if price <= t * 1.008], default=None)
    hit_target = matched_target is not None or fib_info.get("en_piso_dorado", False) or fib_info.get("en_soporte_profundo", False)
    hit_drop_12h = has_klines and drop_from_12h_high >= min_drop
    hit_drop_24h = pct_24h <= -min_drop
    hit_live_drop = (drop_live_pct >= LIVE_TICK_DROP_PCT) or (last_15m_chg <= -1.0 and pct_24h <= -0.8)

    if group == "DESCARTADA":
        if not ALERT_ON_RECHAZO or not ((has_klines and drop_from_12h_high >= 5.5) or pct_24h <= -5.5 or drop_live_pct >= 1.5):
            return None
    elif not (hit_target or hit_drop_12h or hit_drop_24h or hit_live_drop):
        return None

    verdict, light, color_order, prob, bar = compute_rebound_scoring(group, price, vol_24h, rsi6_15, ema99_1d, hit_target, fib_info, drop_live_pct)
    rebote_pct, ganancia_2k_usd, obj_label = estimar_ganancia_rebote_usd(price, open_price, recent_high, fib_info, prob, CAPITAL_REFERENCIA_USD)
    caza_tag = "⚠️ SANGRÍA / EVITAR" if group == "DESCARTADA" else "🎯 CAZA EN SOPORTE" if (hit_target and prob >= 60) else "🔥 CAÍDA EN VIVO" if hit_live_drop else "📉 OPORTUNIDAD EN CAÍDA"
    kind = "RECHAZO" if group == "DESCARTADA" else "CAZA_SOPORTE" if (hit_target and prob >= 60) else "CAIDA_VIVO" if hit_live_drop else "DIP_DROP"

    ts_ms = int(time.time() * 1000)
    url_ia = f"{BASE_URL_NETLIFY}/?coin={base_coin}&price={price}&change={pct_24h}&high={recent_high}&low={min(l15_12h) if l15_12h else price}&v={base_coin}_{ts_ms}"
    url_trade = f"https://www.binance.com/es/trade/{base_coin}_USDT?type=spot"

    card_msg = (
        f"{caza_tag} • <b>{html.escape(base_coin)}</b> | Actual: <code>${fmt(price)}</code> | <b>{pct_24h:+.2f}%</b>\n"
        f"{bar}  (Rebote: <b>{prob}%</b>)\n"
        f"💰 <b>Ref. ${CAPITAL_REFERENCIA_USD:,.0f} USD:</b> rebote est. <code>+{rebote_pct:.2f}%</code> ({html.escape(obj_label)}) → <b>+${ganancia_2k_usd:,.2f} USD</b>\n"
        f"└ <a href=\"{html.escape(url_ia)}\">📊 Resumen IA</a> | <a href=\"{html.escape(url_trade)}\">🔶 Tradear</a>\n"
        f"━━━━━━━━━━━━━━━━━━━━\n"
        f"{light} <b>SENTIMIENTO DE COMPRA : {verdict}</b>\n"
        f"📈 <b>PROBABILIDAD DE REBOTE : {prob}%</b>"
    )

    return {
        "bloque": bloque_nombre,
        "symbol": symbol,
        "coin": base_coin,
        "kind": kind,
        "verdict": verdict,
        "light": light,
        "color_order": color_order,
        "prob": prob,
        "pct_24h": pct_24h,
        "price": price,
        "vol_24h": vol_24h,
        "drop_live_pct": drop_live_pct,
        "drop_since_alert_pct": drop_since_alert_pct,
        "rebote_pct": rebote_pct,
        "ganancia_2k_usd": ganancia_2k_usd,
        "obj_label": obj_label,
        "card_msg": card_msg,
    }


# =====================================================================
# 5. RANKINGS, GRÁFICO Y TELEGRAM
# =====================================================================
def rankear_potencial_rebote(items: List[dict]) -> List[dict]:
    return sorted(items, key=lambda x: (x["prob"], x["ganancia_2k_usd"], -abs(x["pct_24h"])), reverse=True)


def build_two_blocks_ranking_text(bloque_binance_items: List[dict], bloque_favoritas_items: List[dict]) -> str:
    rank_bin = rankear_potencial_rebote(bloque_binance_items)
    rank_fav = rankear_potencial_rebote(bloque_favoritas_items)
    lines = [f"⚡ <b>CAZA EN VIVO EN CAÍDAS • RANKING DE REBOTE (REF. ${CAPITAL_REFERENCIA_USD:,.0f} USD)</b>", "", "🌐 <b>BLOQUE 1 • BINANCE VIVO:</b>"]
    if rank_bin:
        for i, it in enumerate(rank_bin[:7], 1):
            lines.append(f"{i}. {it['light']} <b>{html.escape(it['coin'])}</b> — Rebote <code>{it['prob']}%</code> (<code>{it['pct_24h']:+.1f}%</code> | +${it['ganancia_2k_usd']:,.0f})")
    else:
        lines.append("<i>Sin caídas en vivo con señal activa.</i>")
    lines.extend(["", "⭐ <b>BLOQUE 2 • FAVORITAS:</b>"])
    if rank_fav:
        for i, it in enumerate(rank_fav[:7], 1):
            lines.append(f"{i}. {it['light']} <b>{html.escape(it['coin'])}</b> — Rebote <code>{it['prob']}%</code> (<code>{it['pct_24h']:+.1f}%</code> | +${it['ganancia_2k_usd']:,.0f})")
    else:
        lines.append("<i>Sin favoritas en caída activa.</i>")
    return "\n".join(lines)


def build_summary_chart_png(sorted_items: List[dict]) -> Optional[bytes]:
    if not HAS_MATPLOTLIB or not sorted_items:
        return None
    top_items = sorted_items[:12]
    n = len(top_items)
    fig, ax = plt.subplots(figsize=(max(8.0, min(15.0, n * 0.95 + 2.0)), 4.6), dpi=160)
    bg_color = "#0b0f1c"
    fig.patch.set_facecolor(bg_color)
    ax.set_facecolor(bg_color)
    ax.grid(True, axis="y", color="#1b2438", linestyle="-", linewidth=0.7, zorder=0)
    fill_map = {0: "#ff1744", 1: "#ffd600", 2: "#00e676"}
    x_pos = list(range(n))
    probs = [it["prob"] for it in top_items]
    bars = ax.bar(x_pos, probs, width=0.52, color=[fill_map[it["color_order"]] for it in top_items], zorder=3)
    for bar, it in zip(bars, top_items):
        ax.text(bar.get_x() + bar.get_width() / 2.0, it["prob"] + 2.5, f"{it['prob']}%", ha="center", va="bottom", color="#ffffff", fontsize=9.5, fontweight="bold")
    ax.set_ylim(0, 108)
    ax.set_xticks(x_pos)
    ax.set_xticklabels([f"{it['coin']}\n(+${it['ganancia_2k_usd']:.0f})" for it in top_items], rotation=32, ha="right", color="#cbd5e1", fontsize=8.5)
    ax.tick_params(axis="y", left=False, labelleft=False)
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    plt.tight_layout()
    buf = io.BytesIO()
    fig.savefig(buf, format="png", facecolor=bg_color)
    plt.close(fig)
    buf.seek(0)
    return buf.read()


def _get_telegram_target() -> Optional[Tuple[int, List[str]]]:
    if not TOPIC_ID_PERDEDORAS.isdigit() or int(TOPIC_ID_PERDEDORAS) <= 1:
        return None
    candidates = [c for c in (CHAT_ID_GROUP, CHAT_ID_FALLBACK) if c]
    candidates = list(dict.fromkeys(candidates))
    if not candidates or "TU_BOT_TOKEN_AQUI" in TELEGRAM_BOT_TOKEN:
        return None
    return int(TOPIC_ID_PERDEDORAS), candidates


def send_to_perdedoras_topic(text: str) -> bool:
    target = _get_telegram_target()
    if not target:
        return False
    thread_id, candidates = target
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    for cid in candidates:
        try:
            r = requests.post(url, json={"chat_id": cid, "message_thread_id": thread_id, "text": text, "parse_mode": "HTML", "disable_web_page_preview": True}, timeout=12)
            if r.status_code == 200:
                return True
        except requests.RequestException:
            continue
    return False


def send_photo_to_perdedoras_topic(png_bytes: bytes, caption: str) -> bool:
    target = _get_telegram_target()
    if not target:
        return False
    thread_id, candidates = target
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto"
    for cid in candidates:
        try:
            r = requests.post(
                url,
                data={"chat_id": cid, "message_thread_id": str(thread_id), "caption": caption, "parse_mode": "HTML"},
                files={"photo": ("ranking_rebote_2000usd.png", png_bytes, "image/png")},
                timeout=20,
            )
            if r.status_code == 200:
                return True
        except requests.RequestException:
            continue
    return False


def debe_disparar_en_vivo(prev_entry: dict, item: dict, now: float, cooldown_sec: float) -> bool:
    last_ts = float(prev_entry.get("last_alert_ts") or 0.0)
    if prev_entry.get("last_verdict", "") and prev_entry.get("last_verdict", "") != item["verdict"]:
        return True
    if prev_entry.get("last_kind", "") and prev_entry.get("last_kind", "") != item["kind"] and item["kind"] in ("CAZA_SOPORTE", "CAIDA_VIVO"):
        return True
    if item.get("drop_since_alert_pct", 0.0) >= LIVE_STEP_DROP_PCT:
        return True
    if item.get("drop_live_pct", 0.0) >= (LIVE_STEP_DROP_PCT * 1.25):
        return True
    return (now - last_ts) >= cooldown_sec


# =====================================================================
# 6. PUENTE EXCEL AUTÓNOMO (SIN DEPENDENCIA PREVIA)
# =====================================================================
def cargar_o_iniciar_historial(path: Path) -> "pd.DataFrame":
    if not HAS_EXCEL:
        return None
    for candidate in (path, Path(__file__).resolve().parent / path.name, Path.cwd() / path.name):
        if candidate.is_file():
            try:
                xls = pd.ExcelFile(candidate)
                hoja = "DETALLE_ALERTAS" if "DETALLE_ALERTAS" in xls.sheet_names else xls.sheet_names[0]
                df = pd.read_excel(candidate, sheet_name=hoja)
                for c in COLS_HIST:
                    if c not in df.columns:
                        df[c] = None
                return df[COLS_HIST]
            except Exception as exc:
                print(f"[AVISO] No se pudo leer {candidate} ({exc}); se inicia desde cero.")
    print("[INFO] Sin Excel previo: se inicia historial nuevo desde cero.")
    return pd.DataFrame(columns=COLS_HIST)


def actualizar_excels_perdedoras(
    bloque_binance_cfg: Dict[str, dict],
    tickers: Dict[str, dict],
    all_triggered: List[dict],
) -> None:
    if not EXPORT_EXCEL_ENABLED or not HAS_EXCEL:
        return

    now_utc = datetime.now(timezone.utc)
    dia = now_utc.strftime("%Y-%m-%d")
    hora = now_utc.strftime("%H:%M:%S")

    nuevas_filas = []
    for sym, cfg in bloque_binance_cfg.items():
        t = tickers.get(sym)
        if not t:
            continue
        pct = float(t.get("priceChangePercent", 0))
        if pct < 0:
            nuevas_filas.append({
                "Fecha": dia,
                "Hora": hora,
                "Moneda": sym.replace("USDT", ""),
                "Par": sym,
                "Precio ($)": float(t.get("lastPrice", 0)),
                "Cambio (%)": pct,
                "Origen": "BINANCE_TOP10_VIVO",
            })
    for it in all_triggered:
        if it["pct_24h"] < 0:
            nuevas_filas.append({
                "Fecha": dia,
                "Hora": hora,
                "Moneda": it["coin"],
                "Par": it["symbol"],
                "Precio ($)": it["price"],
                "Cambio (%)": it["pct_24h"],
                "Origen": it["bloque"],
            })

    df_hist = cargar_o_iniciar_historial(HIST_EXCEL_PATH)
    if nuevas_filas:
        df_hist = pd.concat([df_hist, pd.DataFrame(nuevas_filas)], ignore_index=True)
    df_hist["Moneda"] = df_hist["Moneda"].astype(str).str.upper().str.strip()
    df_hist["Cambio (%)"] = pd.to_numeric(df_hist["Cambio (%)"], errors="coerce")
    df_hist = df_hist[df_hist["Cambio (%)"] < 0].drop_duplicates(subset=["Fecha", "Hora", "Moneda", "Origen"], keep="last")

    resumen_diario = (
        df_hist.groupby(["Fecha", "Moneda"], as_index=False)
        .agg(
            Apariciones=("Moneda", "count"),
            Primera_Hora=("Hora", "min"),
            Ultima_Hora=("Hora", "max"),
            Precio_Min=("Precio ($)", "min"),
            Peor_Cambio_Pct=("Cambio (%)", "min"),
            Cambio_Prom_Pct=("Cambio (%)", "mean"),
        )
        .sort_values(["Fecha", "Peor_Cambio_Pct"], ascending=[True, True])
        if not df_hist.empty else pd.DataFrame(columns=["Fecha", "Moneda", "Apariciones", "Primera_Hora", "Ultima_Hora", "Precio_Min", "Peor_Cambio_Pct", "Cambio_Prom_Pct"])
    )

    with pd.ExcelWriter(HIST_EXCEL_PATH, engine="openpyxl") as writer:
        resumen_diario.to_excel(writer, sheet_name="RESUMEN_DIARIO", index=False)
        df_hist.to_excel(writer, sheet_name="DETALLE_ALERTAS", index=False)

    # Construir PERDEDORAS_BINANCE_MAESTRO.xlsx
    wb = Workbook()
    navy = PatternFill("solid", fgColor="1B365D")
    sub = PatternFill("solid", fgColor="E8EEF5")
    zebra = PatternFill("solid", fgColor="F7F9FC")
    red_fill = PatternFill("solid", fgColor="FCE8E6")
    border = Border(
        left=Side(style="thin", color="D0D7DE"),
        right=Side(style="thin", color="D0D7DE"),
        top=Side(style="thin", color="D0D7DE"),
        bottom=Side(style="thin", color="D0D7DE"),
    )

    def add_sheet(title, banner, headers, rows):
        ws = wb.active if (len(wb.sheetnames) == 1 and wb.active.title == "Sheet") else wb.create_sheet(title)
        ws.title = title
        ws.freeze_panes = "A5"
        ncols = max(len(headers), 1)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
        ws.cell(1, 1, banner).font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        ws.cell(1, 1).fill = navy
        ws.row_dimensions[1].height = 26
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
        ws.cell(2, 1, f"Actualizado: {dia} {hora} UTC | Generación autónoma sin archivos previos").font = Font(name="Calibri", size=9.5, italic=True, color="1B365D")
        ws.cell(2, 1).fill = sub
        for j, h in enumerate(headers, 1):
            c = ws.cell(4, j, h)
            c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            c.fill = navy
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.border = border
        for i, r in enumerate(rows):
            rr = 5 + i
            for j, v in enumerate(r, 1):
                c = ws.cell(rr, j, v)
                c.font = Font(name="Calibri", size=9.5, color="111827")
                if i % 2 == 1:
                    c.fill = zebra
                c.border = border
        for j in range(1, ncols + 1):
            ws.column_dimensions[get_column_letter(j)].width = 20
        return ws

    top10_rows = [
        [sym.replace("USDT", ""), sym, float(tickers[sym].get("lastPrice", 0)), float(tickers[sym].get("priceChangePercent", 0)), float(tickers[sym].get("quoteVolume", 0))]
        for sym in bloque_binance_cfg.keys() if sym in tickers
    ]
    add_sheet("1_TOP10_PERDEDORAS_VIVO", "1. TOP 10 PERDEDORAS BINANCE EN VIVO", ["Moneda", "Par", "Precio ($)", "Cambio 24h (%)", "Vol 24h ($)"], top10_rows)

    hist_rows = (
        df_hist.groupby(["Moneda", "Par"], as_index=False)
        .agg(Dias=("Fecha", "nunique"), Alertas=("Cambio (%)", "count"), Peor_Pct=("Cambio (%)", "min"), Ultima=("Fecha", "max"))
        .sort_values(["Dias", "Peor_Pct"], ascending=[False, True])
        .values.tolist()
        if not df_hist.empty else []
    )
    ws_h = add_sheet("2_HISTORIAL_PERDEDORAS", "2. HISTORIAL CONSOLIDADO (< 0%)", ["Moneda", "Par", "Días", "Alertas Neg.", "Peor Caída (%)", "Última Fecha"], hist_rows)
    if hist_rows:
        ws_h.conditional_formatting.add(f"E5:E{4 + len(hist_rows)}", CellIsRule(operator="lessThan", formula=["-30"], fill=red_fill))

    fav_rows = [
        [sym.replace("USDT", ""), cfg["group"], cfg["allocation"], cfg["profile"], ", ".join(str(x) for x in cfg.get("dip_targets", []))]
        for sym, cfg in ASSETS_DB.items() if cfg["group"] != "DESCARTADA"
    ]
    add_sheet("3_FAVORITAS_PERDEDORAS", "3. FAVORITAS PERDEDORAS (CURADAS)", ["Moneda", "Grupo", "Asignación", "Perfil", "Dip Targets"], fav_rows)

    hist_coins = set(df_hist["Moneda"].unique()) if not df_hist.empty else set()
    fav_coins = {sym.replace("USDT", "") for sym, cfg in ASSETS_DB.items() if cfg["group"] != "DESCARTADA"}
    cruce_rows = [
        [
            it["coin"], it["symbol"], it["bloque"], it["prob"], it["pct_24h"],
            it["coin"] in hist_coins, it["coin"] in fav_coins,
            "FAVORITA_EN_CAIDA" if it["coin"] in fav_coins else "RADAR_REBOTE",
        ]
        for it in all_triggered
    ]
    add_sheet("4_CRUCE_GANADORAS_PE", "4. CRUCE REBOTE / FAVORITAS / HISTORIAL", ["Moneda", "Par", "Bloque", "Prob. Rebote %", "Cambio 24h %", "En Historial", "En Favoritas", "Estado"], cruce_rows)

    kpi_rows = [
        ["Fecha_UTC", dia],
        ["Top10_Binance_Vivo", len(top10_rows)],
        ["Monedas_Historial_Negativo", len(hist_coins)],
        ["Favoritas_Activas", len(fav_rows)],
        ["Alertas_Disparadas_Ciclo", len(all_triggered)],
    ]
    ws_k = add_sheet("5_RESUMEN_EJECUTIVO_KPI", "5. RESUMEN EJECUTIVO KPI", ["Indicador", "Valor"], kpi_rows)
    if top10_rows:
        chart = BarChart()
        chart.type = "bar"
        chart.title = "Top 10 Perdedoras Vivo (Cambio 24h %)"
        ws_src = wb["1_TOP10_PERDEDORAS_VIVO"]
        chart.add_data(Reference(ws_src, min_col=4, min_row=4, max_row=4 + len(top10_rows)), titles_from_data=True)
        chart.set_categories(Reference(ws_src, min_col=1, min_row=5, max_row=4 + len(top10_rows)))
        chart.legend = None
        ws_k.add_chart(chart, "A12")

    wb.save(MAESTRO_EXCEL_PATH)
    print(f"[OK] Excel actualizado: {HIST_EXCEL_PATH} y {MAESTRO_EXCEL_PATH}")


# =====================================================================
# 7. MAIN
# =====================================================================
def load_state() -> dict:
    if STATE_FILE.exists():
        try:
            return json.loads(STATE_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_state(state: dict) -> None:
    STATE_FILE.write_text(json.dumps(state, indent=2), encoding="utf-8")


def main() -> None:
    now = time.time()
    cooldown_sec = COOLDOWN_MINUTES * 60
    state = load_state()
    coins_state = state.setdefault("coins", {})

    tickers, source = get_24h_tickers()
    if not tickers:
        print("[ERROR] No se pudieron obtener los tickers 24h.")
        return

    bloque_binance_cfg = seleccionar_perdedoras_binance_en_vivo(tickers)
    bloque_favoritas_cfg = dict(ASSETS_DB)

    triggered_binance: List[dict] = []
    triggered_favoritas: List[dict] = []

    def procesar_bloque(cfg_map: Dict[str, dict], nombre_bloque: str, destino: List[dict]) -> None:
        for symbol, cfg in cfg_map.items():
            ticker = tickers.get(symbol)
            if not ticker:
                continue
            prev_entry = coins_state.get(symbol, {}) if isinstance(coins_state.get(symbol), dict) else {}
            item = evaluate_symbol(symbol, cfg, ticker, source, prev_entry, nombre_bloque)
            try:
                prev_entry["last_price"] = float(ticker["lastPrice"])
                prev_entry["last_seen_ts"] = now
                coins_state[symbol] = prev_entry
            except Exception:
                pass
            if item and debe_disparar_en_vivo(prev_entry, item, now, cooldown_sec):
                destino.append(item)

    procesar_bloque(bloque_binance_cfg, "BINANCE_VIVO", triggered_binance)
    procesar_bloque(bloque_favoritas_cfg, "FAVORITAS", triggered_favoritas)
    all_triggered = triggered_binance + triggered_favoritas

    actualizar_excels_perdedoras(bloque_binance_cfg, tickers, all_triggered)

    if not all_triggered:
        save_state(state)
        print(f"[{datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}] Sin alertas nuevas.")
        return

    ranking_combinado = rankear_potencial_rebote(all_triggered)
    summary_text = build_two_blocks_ranking_text(triggered_binance, triggered_favoritas)
    chart_png = build_summary_chart_png(ranking_combinado)

    if chart_png:
        if len(summary_text) <= 1000:
            send_photo_to_perdedoras_topic(chart_png, summary_text)
        else:
            send_photo_to_perdedoras_topic(chart_png, f"⚡ <b>RANKING DE REBOTE (REF. ${CAPITAL_REFERENCIA_USD:,.0f} USD)</b>")
            send_to_perdedoras_topic(summary_text)
    else:
        send_to_perdedoras_topic(summary_text)

    alerts_sent = 0
    for item in ranking_combinado:
        if send_to_perdedoras_topic(item["card_msg"]):
            entry = coins_state.setdefault(item["symbol"], {})
            entry["last_alert_ts"] = now
            entry["last_alert_price"] = item["price"]
            entry["last_verdict"] = item["verdict"]
            entry["last_kind"] = item["kind"]
            alerts_sent += 1
            time.sleep(0.35)

    save_state(state)
    print(f"[{datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}] Fichas emitidas: {alerts_sent}")


if __name__ == "__main__":
    main()
