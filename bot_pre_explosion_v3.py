#!/usr/bin/env python3
"""
bot_pre_explosion_v3_sincronizado.py (v5.8 - Unificado SPOT PURO + Sync Integral + Tech Scan Paralelo + Taker Real 5m)
---------------------------------------------------------------------------------------------------------------------------------------------------------------
Ejecución en cadena 100% sincronizada y depurada contra el universo oficial de Cazador Táctico:
  1) Eslabón 1 (JSONs -> Espejo v12 en modo solo lectura respecto a Cazador V6):
- Lee senales_en_vivo.json, reporte_ia_tactico.json y demás *.json externos (sin auto-ingerir estado_alertas_cripto.json).
- Excluye estrictamente High-Caps y la lista maestra unificada de sintéticos *B (incluye SQQQB y TQQQB).
- No modifica HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx (evita colisiones en GitHub Actions).
- Sincroniza novedades sin duplicar en 10_CAZADOR_Y_EMBUDO y depura 10B_ESPEJO_CAZADOR_TACTICO.
  2) Eslabón 2 (Reparación y Sincronización Hojas 1, 3, 4 y 5):
- Corrige las 6 fórmulas de mediana en 1_MOTOR_PATRONES_ACUMULATIVO (H7:H11, H13) con _xlfn.AGGREGATE.
- Sincroniza Spot puro desde 3_REGISTRO_MAESTRO hacia 3_VERDES_ANALISIS, 4_AMARILLAS_ANALISIS y 5_ROJAS_Y_COMPRIMIDAS (Bloque A).
- Depura en 3_VERDES_ANALISIS monedas viejas sin pase SÍ en Cazador Táctico.
  3) Eslabón 3 (Binance Spot Vivo + Sync Real 5B/5C/5D/5E/6/7/8/9/10/15 + Orden por Fecha Descendente):
- Actualiza 5B_COMPRIMIDAS_TRADER y 5D_SEGUIMIENTO_ROJAS_DIARIO hasta el último corte real.
- Sincroniza 6_PREGATILLO_5M_CARRIL2 con las mismas monedas exactas de 5B_COMPRIMIDAS_TRADER y actualiza la referencia de fila en 5B.
- Actualiza y ordena 5C_VERDE_A_ROJA, 5E_TESOROS_CICLO_COMPLETO y 7_AUTOPSIA_1_CORTE_345 por fecha desc.
- Actualiza Bloque A de 8_AUTOPSIA_2_GANADORAS_HOY y 9_AUTOPSIA_3_FORENSE_24H al último corte real.
- Sincroniza faltantes reales de Cazador V6 en 10_CAZADOR_Y_EMBUDO (columna D unificada en escala 0-100) y ordena por fecha desc.
- Actualiza in-place 15_COMPRIMIDAS_SEG_CONTINUO (preserva pestaña, comentarios y limpia estilos previos).
  4) Eslabón 4 (BTC Vivo Blindado + Validación 5m Estricta + Taker Real 5m + Purga de Pares Muertos + Estado JSON Atómico + Telegram Topic 2464).
"""

from __future__ import annotations

import argparse
import concurrent.futures
import json
import logging
import math
import os
import re
import tempfile
import time
import urllib.parse
import urllib.request
from copy import copy
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, overload
from urllib.error import HTTPError
from urllib.parse import quote

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

try:
    from zoneinfo import ZoneInfo
    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone(timedelta(hours=-3))

BOT_NAME = "bot_pre_explosion_v3_sincronizado.py (v5.8-UNIFICADO-PARALELO-TAKER5M)"
DEFAULT_EXCEL_FILE = os.getenv("AUDIT_EXCEL_PATH", "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx").strip()
DEFAULT_CAZADOR_FILE = os.getenv("CAZADOR_EXCEL_PATH", "HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx").strip()
DEFAULT_REPORTE_IA_FILE = os.getenv("REPORTE_IA_TACTICO_PATH", "reporte_ia_tactico.json").strip()
DEFAULT_SIGNALS_FILE = os.getenv("SIGNALS_JSON_PATH", "senales_en_vivo.json").strip()
DEFAULT_STATE_JSON_FILE = os.getenv("STATE_JSON_PATH", "estado_alertas_cripto.json").strip()
DEFAULT_INTERVAL_MIN = float(os.getenv("REPORT_INTERVAL_MIN", "15"))
DEFAULT_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "-1003937091631").strip() or "-1003937091631"
_raw_tid = os.getenv("TELEGRAM_THREAD_ID", os.getenv("TELEGRAM_TOPIC_ID", "2464")).strip()
DEFAULT_THREAD_ID: Optional[int] = int(_raw_tid) if _raw_tid.isdigit() else 2464
DASHBOARD_BASE_URL = os.getenv("DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash").strip()

# Lista maestra unificada (sincronizada con Cazador Táctico y Ganadoras)
EXCLUDED_HIGH_CAP: Set[str] = {
    "BTC", "ETH", "BNB", "SOL", "QNT", "COMP",
    "XRP", "ADA", "DOGE", "TRX",
    "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "DAI", "USDE", "XUSD",
    "EUR", "PAXG", "WBTC", "WETH",
}

EXCLUDED_SYNTHETIC_B: Set[str] = {
    "SOXLB", "SOXSB", "AXTIB", "BABAB", "BMNRB", "BNCB", "BOTB", "BRKBB",
    "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB", "CRWVB", "CYPHB",
    "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB", "GLWB", "HOODB",
    "HPEB", "IBMB", "INTCB", "INTWB", "IRENB", "KORUB", "LITEB", "LLYB",
    "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB", "MUUB", "MVLLB", "NBISB",
    "NVDAB", "POPMARTB", "SKDDB", "SKHYB", "SNDKB", "SNXXB", "AVGOB", "BEB",
    "QQQB", "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB", "AMZNB", "GOOGLB",
    "METAB", "MSFTB", "SQQQB", "TQQQB",
}

EXCLUDED_ALL: Set[str] = EXCLUDED_HIGH_CAP | EXCLUDED_SYNTHETIC_B

WATCHLIST_DEFAULT = [
    "LUNCUSDT", "HMSTRUSDT", "ONDOUSDT", "STOUSDT", "TOWNSUSDT",
    "ACEUSDT", "NEIROUSDT", "PUMPUSDT", "ZAMAUSDT", "COSUSDT", "TUTUSDT"
]
TIMEFRAMES = ["5m", "15m", "1h", "4h", "1d"]

RSI_OVERSOLD = float(os.getenv("RSI_OVERSOLD", "32.0"))
SURGE_24H_THRESHOLD = float(os.getenv("SURGE_24H_THRESHOLD", "20.0"))
VOLUME_SPIKE_RATIO = float(os.getenv("VOLUME_SPIKE_RATIO", "2.2"))
ORDERBOOK_WALL_MULTIPLIER = float(os.getenv("ORDERBOOK_WALL_MULTIPLIER", "4.0"))
WIN_THRESHOLD_PCT = float(os.getenv("WIN_THRESHOLD_PCT", "8.0"))
MAX_BB_1H_COMPRESION_PCT = float(os.getenv("MAX_BB_1H_COMPRESION_PCT", "6.5"))
MAX_BB_WIDTH_OUTLIER_PCT = float(os.getenv("MAX_BB_WIDTH_OUTLIER_PCT", "50.0"))
MIN_VOL_SALTO_VR = float(os.getenv("MIN_VOL_SALTO_VR", "1.65"))
MIN_TAKER_SALTO_VR = float(os.getenv("MIN_TAKER_SALTO_VR", "55.0"))
MIN_VOL_24H_RADAR_VIVO = float(os.getenv("MIN_VOL_24H_RADAR_VIVO", "1500000.0"))
MAX_TECH_SCAN_COINS = int(os.getenv("MAX_TECH_SCAN_COINS", "18"))
TECH_SCAN_WORKERS = max(1, min(6, int(os.getenv("TECH_SCAN_WORKERS", "4"))))
DEPURAR_VERDES_SIN_PASE = os.getenv("DEPURAR_VERDES_SIN_PASE", "1").strip().lower() not in ("0", "false", "no")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [bot_pre_explosion_v3_sync] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("bot_pre_explosion_v3_sync")


@overload
def safe_float(val: Any, default: float = 0.0) -> float: ...


@overload
def safe_float(val: Any, default: None) -> Optional[float]: ...


def safe_float(val: Any, default: Optional[float] = 0.0) -> Optional[float]:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        fval = float(val)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    s = str(val).strip()
    if not s or s in ("-", "N/A", "N/D", "NAN", "None", "null", "—"):
        return default
    if "/" in s:
        try:
            return float(s.split("/")[0])
        except Exception:
            return default
    s = s.replace(",", "").replace("%", "").replace("$", "").strip()
    try:
        fval = float(s)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    except Exception:
        return default


def normalizar_max_subida_pct(val: Any) -> float:
    """
    Convierte 'Máx. Subida (%)' a porcentaje real sin multiplicar dos veces:
- Si viene como string con '%', respeta el número explícito (ej. '8.5%' -> 8.5).
- Si viene numérico y |v| < 1.0, se asume formato decimal de Excel (0.085 -> 8.5).
- Si |v| >= 1.0, se asume ya expresado en porcentaje (ej. 1.2 -> 1.2, 8.5 -> 8.5).
    """
    if val is None:
        return 0.0
    if isinstance(val, str):
        s = val.strip()
        if not s or s in ("-", "N/A", "N/D", "NAN", "None", "null", "—"):
            return 0.0
        has_pct = "%" in s
        fval = safe_float(s, 0.0)
        if has_pct:
            return fval
        return fval * 100.0 if abs(fval) < 1.0 else fval
    fval = safe_float(val, 0.0)
    if fval == 0.0:
        return 0.0
    return fval * 100.0 if abs(fval) < 1.0 else fval


def normalizar_prob_ia_pct(val: Any, default: float = 75.0) -> float:
    """
    Normaliza la probabilidad IA a escala 0-100 para la columna D de 10_CAZADOR_Y_EMBUDO:
- Si viene en escala 0-1 (ej. 0.75) -> 75.0
- Si viene en escala 1-10 (ej. 7.5 o 5) -> 75.0 / 50.0
- Si ya viene en escala 0-100 (ej. 75.0) -> 75.0
    """
    fval = safe_float(val, None)
    if fval is None or fval <= 0:
        return default
    if fval <= 1.0:
        return round(fval * 100.0, 1)
    if fval <= 10.0:
        return round(fval * 10.0, 1)
    return round(min(100.0, fval), 1)


def es_relleno_neutro_5m(bb_1h: Optional[float], vol_5m_mult: Optional[float], taker_buy_pct: Optional[float]) -> bool:
    bb_n = bb_1h in (None, 0.0)
    vol_n = vol_5m_mult in (None, 1.0)
    tk_n = taker_buy_pct in (None, 50.0)
    return bool(bb_n and vol_n and tk_n)


def normalize_coin(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("NAN", "NONE", "NULL", "-", "0", "MONEDA", "TICKER", "SYMBOL"):
        return ""
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    s = s.strip()
    if s in EXCLUDED_ALL:
        return ""
    if len(s) >= 5 and s.endswith("B") and s[:-1].isalpha() and s not in {"BNB", "BGB", "SCB"}:
        if s in EXCLUDED_SYNTHETIC_B or s.endswith(("XB", "LB", "SB", "AB", "DB", "KB", "TB", "NB", "MB")):
            return ""
    return s


def is_excluded_coin(raw: Any) -> bool:
    return normalize_coin(raw) == ""


def calcular_niveles_spot(precio_actual: float, sl_pct: float = 0.035, tp1_pct: float = 0.155, tp2_pct: float = 0.235) -> Tuple[float, float, float]:
    if precio_actual <= 0:
        return 0.0, 0.0, 0.0
    return (
        round(precio_actual * (1.0 - sl_pct), 8),
        round(precio_actual * (1.0 + tp1_pct), 8),
        round(precio_actual * (1.0 + tp2_pct), 8),
    )


def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def _fmt_dia_es(dt: datetime) -> str:
    dias = ["LUNES", "MARTES", "MIÉRCOLES", "JUEVES", "VIERNES", "SÁBADO", "DOMINGO"]
    meses = [
        "", "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
        "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
    ]
    return f"{dt.day:02d} {meses[dt.month]} - {dias[dt.weekday()]}"


def parse_telegram_target(raw_target: str, raw_topic: Optional[int] = None) -> Tuple[str, Optional[int]]:
    s = (raw_target or DEFAULT_CHAT_ID).strip()
    m = re.search(r"t\.me/c/(\d+)(?:/(\d+))?", s)
    if m:
        cid = f"-100{m.group(1)}"
        tid = raw_topic if raw_topic is not None else (int(m.group(2)) if m.group(2) else DEFAULT_THREAD_ID)
        return cid, tid
    return s, (raw_topic if raw_topic is not None else DEFAULT_THREAD_ID)


def construir_url_dashboard(symbol: str, price: float, change_24h: float) -> str:
    coin = symbol.replace("USDT", "") if symbol.endswith("USDT") else symbol
    base = DASHBOARD_BASE_URL if DASHBOARD_BASE_URL.endswith("/") else f"{DASHBOARD_BASE_URL}/"
    return f"{base}?coin={quote(coin)}&price={price}&change={change_24h}"


def escribir_json_atomico(target_path: Path, payload: Dict[str, Any]) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    serialized = json.dumps(payload, ensure_ascii=False, indent=2)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target_path.name}.", suffix=".tmp", dir=str(target_path.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(serialized)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(str(tmp_path), str(target_path))
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass
        raise


def guardar_excel_atomico(wb: openpyxl.Workbook, target_path: Path) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target_path.name}.", suffix=".tmp.xlsx", dir=str(target_path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(tmp_path)
        os.replace(str(tmp_path), str(target_path))
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass
        raise


def detectar_salto_verde_a_rojo(
    catalogacion: str,
    bb_1h: float,
    vol_mult: float,
    taker_buy_pct: float,
    var_24h: float,
    alineacion_pts: int,
    historial_cazador: Optional[Dict[str, Any]] = None,
    texto_senales: str = "",
) -> bool:
    cat_u = str(catalogacion or "").strip().upper()
    txt_u = str(texto_senales or "").strip().upper()
    if any(k in (cat_u + " " + txt_u) for k in ("SALTO_VERDE_ROJO", "VERDE_A_ROJO", "VERDE_ROJO", "SALTO_DIRECTO", "IGNICION_DIRECTA")):
        return True

    st = historial_cazador or {}
    v_cnt = int(safe_float(st.get("veces_verde"), 0))
    a_cnt = int(safe_float(st.get("veces_amarilla"), 0))
    r_cnt = int(safe_float(st.get("veces_roja"), 0))

    viene_de_verde_directo = ("VERDE" in cat_u) or (v_cnt > 0 and a_cnt == 0) or (r_cnt > 0 and a_cnt == 0 and v_cnt > 0)
    esta_comprimida = (0.0 < bb_1h <= MAX_BB_1H_COMPRESION_PCT)
    ignicion_fuerte = (
        vol_mult >= MIN_VOL_SALTO_VR
        and taker_buy_pct >= MIN_TAKER_SALTO_VR
        and alineacion_pts >= 3
        and (-2.0 <= var_24h <= 18.0)
    )
    return bool((viene_de_verde_directo or esta_comprimida) and ignicion_fuerte)


def construir_radar_vivo_binance(
    tickers_24h: Dict[str, Dict[str, float]],
    caz_coins: set,
    tech_map: Dict[str, Dict[str, Any]],
    top_n: int = 15,
) -> List[Dict[str, Any]]:
    candidatas: List[Dict[str, Any]] = []
    for raw_coin, t in tickers_24h.items():
        coin = normalize_coin(raw_coin)
        if not coin:
            continue
        p_act = safe_float(t.get("lastPrice"), 0.0)
        chg_24h = safe_float(t.get("priceChangePercent"), 0.0)
        q_vol = safe_float(t.get("quoteVolume"), 0.0)
        high_p = safe_float(t.get("highPrice"), p_act)

        if p_act <= 0 or q_vol < MIN_VOL_24H_RADAR_VIVO:
            continue
        if not (3.5 <= chg_24h <= 18.5):
            continue
        retroceso_pico_pct = ((p_act - high_p) / high_p * 100.0) if high_p > 0 else 0.0
        if retroceso_pico_pct < -5.0:
            continue

        en_cazador = coin in caz_coins
        tm = tech_map.get(coin, {})
        dato_5m_ok = bool(tm.get("dato_5m_valido", False))
        vol_mult = tm.get("vol_5m_mult") if dato_5m_ok else None
        taker_pct = tm.get("taker_buy_pct") if dato_5m_ok else None
        taker_real_5m = tm.get("taker_buy_5m_real_pct") if dato_5m_ok else None

        score_radar = round(
            min(100.0, (chg_24h * 3.2) + (15.0 if en_cazador else 0.0) + min(25.0, math.log10(max(1.0, q_vol / 1e6)) * 18.0)),
            1,
        )
        candidatas.append({
            "coin": coin,
            "symbol": f"{coin}USDT",
            "precio": p_act,
            "cambio_24h_pct": round(chg_24h, 2),
            "volumen_24h_usdt": round(q_vol, 2),
            "retroceso_desde_max_pct": round(retroceso_pico_pct, 2),
            "en_boveda_cazador": en_cazador,
            "prioridad_radar": "PRIORIDAD_MAXIMA_CRUCE" if en_cazador else "IGNICION_EXTERNA_TEMPRANA",
            "score_radar_vivo": score_radar,
            "dato_5m_valido": dato_5m_ok,
            "vol_5m_mult": vol_mult,
            "taker_buy_pct": taker_pct,
            "taker_buy_5m_real_pct": taker_real_5m,
            "stop_loss": round(p_act * 0.965, 8),
            "tp1": round(p_act * 1.155, 8),
            "dashboard_url": construir_url_dashboard(f"{coin}USDT", p_act, chg_24h),
        })

    candidatas.sort(key=lambda x: (-int(x["en_boveda_cazador"]), -x["score_radar_vivo"], -x["volumen_24h_usdt"]))
    return candidatas[:top_n]


# ==============================================================================
# INDICADORES TECNICOS, ORDENES Y CEBOS ESCALONADOS (SPOT SIN APALANCAMIENTO)
# ==============================================================================
def sma(values: List[float], period: int) -> Optional[float]:
    if len(values) < period or period <= 0:
        return None
    return sum(values[-period:]) / period


def ema_series(values: List[float], period: int) -> List[Optional[float]]:
    if not values or period <= 0:
        return []
    if len(values) < period:
        return [None] * len(values)
    k = 2.0 / (period + 1.0)
    seed = sum(values[:period]) / period
    out: List[Optional[float]] = [None] * (period - 1) + [seed]
    prev = seed
    for price in values[period:]:
        curr = (price - prev) * k + prev
        out.append(curr)
        prev = curr
    return out


def ema_latest(values: List[float], period: int) -> Optional[float]:
    series = ema_series(values, period)
    return series[-1] if series else None


def rsi_latest(closes: List[float], period: int = 14) -> Optional[float]:
    if len(closes) <= period:
        return None
    gains = [max(closes[i] - closes[i - 1], 0.0) for i in range(1, len(closes))]
    losses = [max(closes[i - 1] - closes[i], 0.0) for i in range(1, len(closes))]
    avg_gain = sum(gains[:period]) / period
    avg_loss = sum(losses[:period]) / period
    for i in range(period, len(gains)):
        avg_gain = (avg_gain * (period - 1) + gains[i]) / period
        avg_loss = (avg_loss * (period - 1) + losses[i]) / period
    if avg_loss == 0.0:
        return 100.0 if avg_gain > 0 else 50.0
    return 100.0 - (100.0 / (1.0 + (avg_gain / avg_loss)))


def macd_latest(closes: List[float], fast: int = 12, slow: int = 26, signal: int = 9) -> Dict[str, Optional[float]]:
    if len(closes) < slow + signal:
        return {"macd": None, "signal": None, "histogram": None}
    ef = ema_series(closes, fast)
    es = ema_series(closes, slow)
    line = [f - s for f, s in zip(ef, es) if f is not None and s is not None]
    if len(line) < signal:
        return {"macd": None, "signal": None, "histogram": None}
    sig = ema_series(line, signal)
    m_val = line[-1]
    s_val = sig[-1]
    return {"macd": m_val, "signal": s_val, "histogram": (m_val - s_val) if (m_val is not None and s_val is not None) else None}


def bollinger_latest(
    values: List[float],
    period: int = 20,
    mult: float = 2.0,
    max_width_pct: float = MAX_BB_WIDTH_OUTLIER_PCT,
) -> Dict[str, Optional[float]]:
    if len(values) < period or period <= 1:
        return {"mid": None, "upper": None, "lower": None, "width_pct": None, "percent_b": None}
    win = values[-period:]
    mid = sum(win) / period
    if mid <= 0:
        return {"mid": None, "upper": None, "lower": None, "width_pct": None, "percent_b": None}
    std = math.sqrt(sum((x - mid) ** 2 for x in win) / period)
    upper = mid + mult * std
    lower = mid - mult * std
    width_pct = (upper - lower) / mid * 100.0
    if width_pct < 0 or width_pct > max_width_pct:
        width_pct = None
    span = upper - lower
    pct_b = ((values[-1] - lower) / span) if span > 0 else None
    return {
        "mid": mid,
        "upper": upper,
        "lower": lower,
        "width_pct": round(width_pct, 2) if width_pct is not None else None,
        "percent_b": round(pct_b, 3) if pct_b is not None else None,
    }


def supertrend_latest(highs: List[float], lows: List[float], closes: List[float], period: int = 10, multiplier: float = 3.0) -> Optional[str]:
    n = len(closes)
    if n < period + 1 or not (len(highs) == len(lows) == n):
        return None
    trs = [max(highs[i] - lows[i], abs(highs[i] - closes[i - 1]), abs(lows[i] - closes[i - 1])) for i in range(1, n)]
    if len(trs) < period:
        return None
    atr = sum(trs[-period:]) / period
    hl2 = (highs[-1] + lows[-1]) / 2.0
    upper_band = hl2 + multiplier * atr
    lower_band = hl2 - multiplier * atr
    if closes[-1] > upper_band:
        return "ALCISTA"
    if closes[-1] < lower_band:
        return "BAJISTA"
    return "ALCISTA" if closes[-1] >= hl2 else "BAJISTA"


def analizar_libro_ordenes(orderbook: Dict[str, Any], current_price: float) -> Dict[str, Any]:
    bids = orderbook.get("bids", [])
    asks = orderbook.get("asks", [])
    bid_qtys = [float(b[1]) for b in bids if len(b) >= 2]
    ask_qtys = [float(a[1]) for a in asks if len(a) >= 2]
    avg_bid = (sum(bid_qtys) / len(bid_qtys)) if bid_qtys else 0.0
    avg_ask = (sum(ask_qtys) / len(ask_qtys)) if ask_qtys else 0.0
    muro_soporte = None
    for b in bids:
        if len(b) >= 2:
            p, q = float(b[0]), float(b[1])
            if avg_bid > 0 and q >= avg_bid * ORDERBOOK_WALL_MULTIPLIER:
                muro_soporte = {"precio": p, "cantidad": q, "ratio_promedio": round(q / avg_bid, 2)}
                break
    muro_resistencia = None
    for a in asks:
        if len(a) >= 2:
            p, q = float(a[0]), float(a[1])
            if avg_ask > 0 and q >= avg_ask * ORDERBOOK_WALL_MULTIPLIER:
                muro_resistencia = {"precio": p, "cantidad": q, "ratio_promedio": round(q / avg_ask, 2)}
                break
    total_bid = sum(bid_qtys[:20])
    total_ask = sum(ask_qtys[:20])
    imb = (total_bid / total_ask) if total_ask > 0 else 1.0
    denom = total_bid + total_ask
    taker_buy_pct: Optional[float] = round((total_bid / denom) * 100.0, 1) if denom > 0 else None
    return {
        "muro_soporte": muro_soporte,
        "muro_resistencia": muro_resistencia,
        "imbalance_bid_ask": round(imb, 2),
        "taker_buy_pct": taker_buy_pct,
        "precio_referencia": current_price,
    }


def calcular_niveles_escalonados(precio_actual: float, soporte_cercano: Optional[float] = None) -> List[Dict[str, Any]]:
    base = soporte_cercano if (soporte_cercano and 0 < soporte_cercano < precio_actual) else precio_actual
    descuentos = [0.02, 0.05, 0.09, 0.14]
    pesos = [0.20, 0.25, 0.25, 0.30]
    return [
        {"tramo": f"Cebo {i}", "precio_limite": base * (1.0 - d), "descuento_pct": round(d * 100.0, 1), "asignacion_pct": int(w * 100)}
        for i, (d, w) in enumerate(zip(descuentos, pesos), start=1)
    ]


def evaluar_candidata_ia_spot(analisis: Dict[str, Any]) -> Dict[str, Any]:
    tf1h = analisis.get("timeframes", {}).get("1h", {})
    tf15m = analisis.get("timeframes", {}).get("15m", {})
    bb1h = tf1h.get("bollinger", {})
    bb15m = tf15m.get("bollinger", {})
    ob = analisis.get("libro_ordenes", {})
    faltantes: List[str] = []
    if not analisis.get("precio") or float(analisis["precio"]) <= 0:
        faltantes.append("precio")
    if tf1h.get("rsi14") is None:
        faltantes.append("rsi14_1h")
    if tf1h.get("vol_ratio") is None or float(tf1h.get("vol_ratio") or 0) <= 0:
        faltantes.append("vol_ratio_1h")
    if bb1h.get("width_pct") is None or bb1h.get("percent_b") is None:
        faltantes.append("bollinger_1h")
    if faltantes:
        return {
            "datos_completos": "NO",
            "faltantes": ", ".join(faltantes),
            "estado_candidata": "DATOS_INCOMPLETOS",
            "score_seleccion": 0.0,
            "salto_verde_rojo": False,
            "que_falta_gatillo": f"Completar: {','.join(faltantes)}",
        }
    chg24 = float(analisis.get("cambio_24h_pct", 0.0))
    rsi1h = float(tf1h.get("rsi14", 50.0))
    vol1h = float(tf1h.get("vol_ratio") or 0.0)
    vol15m = float(tf15m.get("vol_ratio") or 0.0)
    imb = float(ob.get("imbalance_bid_ask", 1.0))
    taker_raw = analisis.get("taker_buy_5m_real_pct")
    if taker_raw is None:
        taker_raw = ob.get("taker_buy_pct")
    taker_pct = safe_float(taker_raw, 0.0) if taker_raw is not None else 0.0
    width1h = float(bb1h.get("width_pct", 99.0))
    pct_b1h = float(bb1h.get("percent_b", 0.5))
    pct_b15m = float(bb15m.get("percent_b", 0.5))
    al_pts = int(safe_float(analisis.get("alineacion_5m_pts"), 0))

    if chg24 >= SURGE_24H_THRESHOLD or pct_b1h > 1.05:
        return {
            "datos_completos": "SÍ",
            "faltantes": "-",
            "estado_candidata": "DESCARTADA_EXTENDIDA",
            "score_seleccion": 15.0,
            "salto_verde_rojo": False,
            "que_falta_gatillo": "Subida extendida; evitar persecución",
        }
    score = 0.0
    faltas: List[str] = []
    if width1h <= 8.0:
        score += 30.0
    elif width1h <= 14.0:
        score += 18.0
    else:
        faltas.append(f"BB Width 1H ({width1h:.1f}% <= 8%)")
    if 0.15 <= pct_b1h <= 0.85:
        score += 20.0
    else:
        faltas.append(f"%B 1H ({pct_b1h:.2f})")
    if 33.0 <= rsi1h <= 68.0:
        score += 20.0
    else:
        faltas.append(f"RSI 1H ({rsi1h:.1f})")
    if vol1h >= 1.25:
        score += 15.0
    else:
        faltas.append(f"Vol 1H ({vol1h:.2f}x)")
    if vol15m >= 1.35:
        score += 15.0
    else:
        faltas.append(f"Vol 15m ({vol15m:.2f}x)")
    if imb >= 1.20:
        score += 5.0
    if taker_raw is None:
        faltas.append("Taker Buy sin dato")
    elif taker_pct < 55.0:
        faltas.append(f"Taker Buy bajo ({taker_pct:.1f}% < 55%)")

    salto_vr = detectar_salto_verde_a_rojo(
        catalogacion="VERDE_COMPRIMIDA" if width1h <= MAX_BB_1H_COMPRESION_PCT else "ROJA",
        bb_1h=width1h,
        vol_mult=max(vol15m, vol1h),
        taker_buy_pct=taker_pct,
        var_24h=chg24,
        alineacion_pts=al_pts,
    )
    if salto_vr:
        score += 12.0

    score = round(min(score, 100.0), 1)
    if salto_vr and taker_pct >= 58.0 and al_pts >= 3:
        estado = "SALTO_VERDE_ROJO_LISTA_GATILLO"
    elif score >= 75.0 and pct_b15m >= 0.70 and vol15m >= 1.35 and taker_pct >= 58.0 and al_pts >= 3:
        estado = "ELEGIDA_LISTA_GATILLO"
    elif score >= 60.0 and taker_pct >= 55.0:
        estado = "ELEGIDA_VIGILAR_COMPRESION"
    else:
        estado = "EN_ESPERA_CONDICION"

    return {
        "datos_completos": "SÍ",
        "faltantes": "-",
        "estado_candidata": estado,
        "score_seleccion": score,
        "salto_verde_rojo": salto_vr,
        "que_falta_gatillo": "Salto directo Verde->Rojo detectado" if salto_vr else ("Lista para gatillo" if not faltas else " | ".join(faltas)),
    }


def calcular_alineacion_5m(
    precio: float,
    cambio_24h: float,
    tf_data: Dict[str, Dict[str, Any]],
    ob: Dict[str, Any],
) -> Tuple[int, str]:
    puntos = 0
    tf15 = tf_data.get("15m", {})
    tf1h = tf_data.get("1h", {})
    tf4h = tf_data.get("4h", {})

    ma7_15 = tf15.get("ma7")
    ma25_15 = tf15.get("ma25")
    if precio > 0 and ma7_15 is not None and ma25_15 is not None:
        if precio >= ma7_15 and ma7_15 >= ma25_15:
            puntos += 1
    elif cambio_24h > 0:
        puntos += 1

    rsi15 = tf15.get("rsi14")
    rsi1h = tf1h.get("rsi14")
    if rsi15 is not None and 45.0 <= float(rsi15) <= 75.0:
        puntos += 1
    elif rsi1h is not None and 42.0 <= float(rsi1h) <= 72.0:
        puntos += 1

    vol15 = safe_float(tf15.get("vol_ratio"), 0.0)
    vol1h = safe_float(tf1h.get("vol_ratio"), 0.0)
    if vol15 >= 1.20 or vol1h >= 1.25:
        puntos += 1

    st4h = tf4h.get("supertrend")
    imb = safe_float(ob.get("imbalance_bid_ask"), 1.0)
    if st4h == "ALCISTA" or imb >= 1.15:
        puntos += 1

    puntos = max(0, min(4, puntos))
    return puntos, f"{puntos}/4"


_GEMINI_RESOLVED_ENDPOINT: Optional[str] = None
_GEMINI_DISABLED_FOR_RUN: bool = False


def _descubrir_endpoint_gemini() -> Optional[str]:
    global _GEMINI_RESOLVED_ENDPOINT, _GEMINI_DISABLED_FOR_RUN
    if _GEMINI_DISABLED_FOR_RUN:
        return None
    if _GEMINI_RESOLVED_ENDPOINT:
        return _GEMINI_RESOLVED_ENDPOINT
    if not GEMINI_API_KEY:
        _GEMINI_DISABLED_FOR_RUN = True
        return None
    preferidos = [GEMINI_MODEL.replace("models/", "").strip(), "gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-2.0-flash"]
    for api_ver in ("v1beta", "v1"):
        list_url = f"https://generativelanguage.googleapis.com/{api_ver}/models?key={quote(GEMINI_API_KEY)}"
        try:
            with urllib.request.urlopen(urllib.request.Request(list_url), timeout=5) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                avail = [f"{api_ver}/{m.get('name')}" for m in data.get("models", []) if "generateContent" in m.get("supportedGenerationMethods", [])]
                for pref in preferidos:
                    for ep in avail:
                        if pref and ep.endswith(f"/{pref}"):
                            _GEMINI_RESOLVED_ENDPOINT = f"https://generativelanguage.googleapis.com/{ep}:generateContent"
                            return _GEMINI_RESOLVED_ENDPOINT
        except Exception:
            continue
    _GEMINI_DISABLED_FOR_RUN = True
    return None


def generar_lectura_gemini(analisis: Dict[str, Any]) -> str:
    fallback = f"{analisis.get('coin', '?')}: alerta {analisis.get('tipo_alerta', 'MONITOREO')} ({safe_float(analisis.get('cambio_24h_pct')):+.2f}% 24h)."
    ep = _descubrir_endpoint_gemini()
    if not ep:
        return fallback
    prompt = f"Resume en 1 frase objetiva spot (sin apalancamiento) y precaución ante entradas impulsivas: {json.dumps(analisis, ensure_ascii=False)}"
    payload = {"contents": [{"parts": [{"text": prompt}]}]}
    try:
        req = urllib.request.Request(
            f"{ep}?key={quote(GEMINI_API_KEY)}",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=6) as resp:
            res = json.loads(resp.read().decode("utf-8"))
            parts = res.get("candidates", [{}])[0].get("content", {}).get("parts", [])
            if parts and parts[0].get("text"):
                return parts[0]["text"].strip()
    except Exception:
        pass
    return fallback


# ==============================================================================
# ESLABON 1: CONEXION CON ARCHIVOS JSON (CAZADOR V6 SOLO LECTURA)
# ==============================================================================
def descubrir_archivos_json(primary_signals: Path, state_json: Path, extra_jsons: Optional[List[Path]] = None) -> List[Path]:
    exclude_self = {state_json.name.lower(), "estado_alertas_cripto.json"}
    candidates: List[Path] = []
    for p in ([primary_signals, Path(DEFAULT_REPORTE_IA_FILE)] + (extra_jsons or [])) + [
        Path("senales_en_vivo.json"),
        Path("reporte_ia_tactico.json"),
        Path("alertas_cripto.json"),
        Path("cazador_tactico.json"),
        Path("aprendizaje_trader_ia_beta.json"),
        Path("estado_matriz_central.json"),
        Path("estado_pre_explosion.json"),
        Path("estado_trader_ia_autonomo.json"),
        Path("estado_trader_ia_autonomo_beta.json"),
        Path("reporte_ia_pre_explosion.json"),
    ]:
        if p and p.exists() and p.name.lower() not in exclude_self:
            candidates.append(p)
    for p in sorted(Path(".").glob("*.json")):
        name_l = p.name.lower()
        if name_l in exclude_self:
            continue
        if any(k in name_l for k in ("senal", "señal", "alerta", "estado", "cripto", "crypto", "cazador", "pre_explosion", "explosion", "matriz", "trader", "aprendizaje", "tactico")):
            candidates.append(p)
    seen: Set[str] = set()
    ordered: List[Path] = []
    for c in candidates:
        rp = str(c.resolve())
        if rp not in seen:
            seen.add(rp)
            ordered.append(c)
    return ordered


def _extraer_items_desde_json(obj: Any, source_name: str) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    raw_list: List[Any] = []
    if isinstance(obj, list):
        raw_list = obj
    elif isinstance(obj, dict):
        for key in (
            "activos", "senales", "señales", "senales_activas_evaluadas", "alertas",
            "items", "data", "monedas", "resultados", "candidatas", "saltos_verde_a_rojo", "top_candidatas",
        ):
            if isinstance(obj.get(key), list):
                raw_list.extend(obj[key])
        if not raw_list and any(k in obj for k in ("moneda", "symbol", "coin", "ticker")):
            raw_list = [obj]

    for item in raw_list:
        if not isinstance(item, dict):
            continue
        mon = normalize_coin(item.get("moneda") or item.get("coin") or item.get("symbol") or item.get("ticker"))
        if not mon:
            continue
        cat_raw = str(item.get("catalogacion") or item.get("catalogación") or item.get("color") or item.get("etapa_base") or "").strip().upper()
        alerta_s = str(item.get("tipo_alerta") or item.get("estado_candidata") or item.get("etapa") or item.get("etapa_actual") or "").upper()
        salto_flag = bool(item.get("salto_verde_rojo")) or any(
            k in (cat_raw + " " + alerta_s) for k in ("SALTO_VERDE_ROJO", "VERDE_A_ROJO", "VERDE_ROJO", "SALTO_DIRECTO")
        )
        if not cat_raw:
            if "EXPLOSION" in alerta_s or "IMPULSO" in alerta_s or "ROJ" in alerta_s or salto_flag:
                cat_raw = "ROJA"
            elif "SOBREVENTA" in alerta_s or "GATILLO" in alerta_s or "VERD" in alerta_s:
                cat_raw = "VERDE"
            else:
                cat_raw = "AMARILLA"
        elif cat_raw == "ROJO":
            cat_raw = "ROJA"
        elif cat_raw == "AMARILLO":
            cat_raw = "AMARILLA"

        ts_raw = str(item.get("timestamp_utc") or item.get("actualizado_utc") or item.get("fecha") or "")
        fecha_s = ts_raw[:10] if len(ts_raw) >= 10 and re.match(r"^\d{4}-\d{2}-\d{2}$", ts_raw[:10]) else ahora_art().strftime("%Y-%m-%d")
        hora_s = str(item.get("hora") or (ts_raw[11:16] if len(ts_raw) >= 16 else ahora_art().strftime("%H:%M")))
        p_ini = safe_float(item.get("precio_inicial") if item.get("precio_inicial") is not None else (item.get("precio_inicio") if item.get("precio_inicio") is not None else (item.get("precio_actual") if item.get("precio_actual") is not None else item.get("precio"))), 0.0)
        var24 = safe_float(item.get("var_24h") if item.get("var_24h") is not None else item.get("cambio_24h_pct"), 0.0)
        vol1h_raw = item.get("vol_1h") or item.get("vol_5m_mult") or item.get("timeframes", {}).get("1h", {}).get("vol_ratio")
        vol1h = safe_float(vol1h_raw, 0.0) if vol1h_raw is not None else None
        prob_ia = normalizar_prob_ia_pct(item.get("prob_ia") or item.get("blindaje_pct") or item.get("evaluacion_ia", {}).get("score_seleccion"), 75.0)
        bb_1h_raw = item.get("bb_1h") if item.get("bb_1h") is not None else item.get("timeframes", {}).get("1h", {}).get("bollinger", {}).get("width_pct")
        bb_1h = safe_float(bb_1h_raw, 0.0) if bb_1h_raw is not None else None
        if bb_1h is not None and (bb_1h < 0 or bb_1h > MAX_BB_WIDTH_OUTLIER_PCT):
            bb_1h = None
        taker_raw = item.get("taker_buy_pct") if item.get("taker_buy_pct") is not None else (item.get("taker_buy") or item.get("libro_ordenes", {}).get("taker_buy_pct"))
        taker_buy_pct = safe_float(taker_raw, 0.0) if taker_raw is not None else None
        alineacion_5m = str(item.get("alineacion_5m") or "N/D").strip()

        es_neutro = es_relleno_neutro_5m(bb_1h, vol1h, taker_buy_pct)
        dato_5m_valido = bool(
            item.get("dato_5m_valido", False)
            and (vol1h is not None)
            and (taker_buy_pct is not None)
            and (not es_neutro)
        )

        rows.append({
            "moneda": mon,
            "catalogacion": cat_raw,
            "salto_verde_rojo": salto_flag,
            "fecha": fecha_s,
            "hora": hora_s,
            "etapa": str(item.get("etapa") or item.get("etapa_actual") or item.get("tipo_alerta") or ("SALTO_VERDE_ROJO" if salto_flag else "JSON_LIVE")),
            "precio_inicial": p_ini,
            "var_24h": var24,
            "vol_1h": vol1h,
            "vol_5m_mult": safe_float(item.get("vol_5m_mult"), vol1h if vol1h is not None else 0.0) if (item.get("vol_5m_mult") is not None or vol1h is not None) else None,
            "bb_1h": bb_1h if dato_5m_valido else None,
            "taker_buy_pct": taker_buy_pct if dato_5m_valido else None,
            "alineacion_5m": alineacion_5m if dato_5m_valido else "N/D",
            "dato_5m_valido": dato_5m_valido,
            "prob_ia": prob_ia,
            "taker_buy": taker_buy_pct if dato_5m_valido else None,
            "contexto_btc": str(item.get("contexto_btc") or "SIN_DATO"),
            "precio_maximo": safe_float(item.get("precio_maximo"), p_ini),
            "lectura_ia": str(item.get("lectura_ia") or item.get("dictamen_ia") or ""),
            "dashboard_url": str(item.get("dashboard_url") or ""),
            "origen_json": source_name,
        })
    return rows


def cargar_y_sincronizar_jsons(
    primary_signals: Path,
    state_json: Path,
    cazador_xlsx: Optional[Path] = None,
    extra_jsons: Optional[List[Path]] = None,
    dry_run: bool = False,
) -> Dict[str, Any]:
    json_files = descubrir_archivos_json(primary_signals, state_json, extra_jsons)
    collected_items: List[Dict[str, Any]] = []
    loaded_names: List[str] = []
    json_by_coin: Dict[str, Dict[str, Any]] = {}
    corte_cazador_art: str = ""

    for jf in json_files:
        try:
            parsed = json.loads(jf.read_text(encoding="utf-8"))
            if isinstance(parsed, dict) and jf.name == "reporte_ia_tactico.json":
                corte_cazador_art = str(parsed.get("corte_vivo_art") or parsed.get("fecha_actualizacion") or "").strip()
            items = _extraer_items_desde_json(parsed, jf.name)
            collected_items.extend(items)
            loaded_names.append(jf.name)
            for it in items:
                prev_it = json_by_coin.get(it["moneda"])
                if prev_it and prev_it.get("salto_verde_rojo") and not it.get("salto_verde_rojo"):
                    it["salto_verde_rojo"] = True
                if prev_it and prev_it.get("dato_5m_valido") and not it.get("dato_5m_valido"):
                    continue
                json_by_coin[it["moneda"]] = it
        except Exception as exc:
            logger.warning("No se pudo leer JSON %s: %s", jf.name, exc)

    return {
        "archivos_json": loaded_names,
        "total_items_json": len(collected_items),
        "items_lista": collected_items,
        "agregados_cazador": 0,
        "corte_cazador_art": corte_cazador_art,
        "por_moneda": json_by_coin,
    }


def depurar_espejo_cazador_v12(wb: openpyxl.Workbook) -> int:
    if "10B_ESPEJO_CAZADOR_TACTICO" not in wb.sheetnames:
        return 0
    ws10b = wb["10B_ESPEJO_CAZADOR_TACTICO"]
    max_c = ws10b.max_column
    kept_rows: List[List[Any]] = []
    removed = 0
    for r in range(5, ws10b.max_row + 1):
        raw_m = ws10b.cell(r, 2).value
        if raw_m is None or str(raw_m).strip() == "":
            continue
        mon = normalize_coin(raw_m)
        if not mon:
            removed += 1
            continue
        row_vals = [ws10b.cell(r, c).value for c in range(1, max_c + 1)]
        row_vals[0] = len(kept_rows) + 1
        row_vals[1] = mon
        kept_rows.append(row_vals)

    old_count = ws10b.max_row - 4
    if removed > 0:
        for idx, row_vals in enumerate(kept_rows):
            target_r = 5 + idx
            for c, val in enumerate(row_vals, start=1):
                ws10b.cell(target_r, c).value = val
        if old_count > len(kept_rows):
            ws10b.delete_rows(5 + len(kept_rows), old_count - len(kept_rows))
        ws10b["A1"].value = re.sub(r"\(\d+\s+MONEDAS", f"({len(kept_rows)} MONEDAS", str(ws10b["A1"].value or ""))
        logger.info("Depuradas %d filas excluidas/sintéticas en 10B_ESPEJO_CAZADOR_TACTICO (quedan %d).", removed, len(kept_rows))
    return removed


def sincronizar_cazador_en_libro_v12(
    wb: openpyxl.Workbook,
    json_ctx: Dict[str, Any],
    tickers_24h: Dict[str, Dict[str, float]],
) -> int:
    depurar_espejo_cazador_v12(wb)
    items = json_ctx.get("items_lista", [])
    agregados_10 = 0
    if "10_CAZADOR_Y_EMBUDO" in wb.sheetnames and items:
        ws10 = wb["10_CAZADOR_Y_EMBUDO"]
        existing_10: Set[Tuple[str, str, str]] = set()
        for r in range(5, ws10.max_row + 1):
            f_s = str(ws10.cell(r, 1).value or "")[:10]
            m_s = normalize_coin(ws10.cell(r, 2).value)
            c_s = str(ws10.cell(r, 3).value or "").strip().upper()
            if m_s:
                existing_10.add((f_s, m_s, c_s))

        for it in items:
            m = normalize_coin(it["moneda"])
            cat = it["catalogacion"]
            f_str = it["fecha"]
            if not m or cat not in ("VERDE", "AMARILLA", "ROJA"):
                continue
            if tickers_24h and m not in tickers_24h:
                continue
            key10 = (f_str, m, cat)
            if key10 in existing_10:
                continue
            p_val = it["precio_inicial"]
            if p_val <= 0 and m in tickers_24h:
                p_val = tickers_24h[m]["lastPrice"]

            es_salto_vr = bool(it.get("salto_verde_rojo")) or detectar_salto_verde_a_rojo(
                catalogacion=cat,
                bb_1h=safe_float(it.get("bb_1h"), 0.0),
                vol_mult=safe_float(it.get("vol_5m_mult"), safe_float(it.get("vol_1h"), 0.0)),
                taker_buy_pct=safe_float(it.get("taker_buy_pct"), 0.0),
                var_24h=safe_float(it.get("var_24h"), 0.0),
                alineacion_pts=int(safe_float(it.get("alineacion_5m"), 0)),
                texto_senales=str(it.get("etapa") or ""),
            )
            accion_embudo = "ENVIADA_PRE_EXPLOSION" if (cat == "ROJA" or es_salto_vr) else "RETENER_EN_CAZADOR"
            estado_madurez = "SALTO_DIRECTO_VERDE_ROJO" if es_salto_vr else "EN_MADURACION (<=3d)"

            nr = ws10.max_row + 1
            ws10.cell(nr, 1, f_str)
            ws10.cell(nr, 2, m)
            ws10.cell(nr, 3, cat)
            ws10.cell(nr, 4, normalizar_prob_ia_pct(it.get("prob_ia"), 75.0))
            ws10.cell(nr, 5, p_val)
            ws10.cell(nr, 6, "1d")
            ws10.cell(nr, 7, accion_embudo)
            ws10.cell(nr, 8, estado_madurez)
            ws10.cell(nr, 9, f"Sincronizado en cadena desde {it['origen_json']}" + (" [SALTO VERDE->ROJO]" if es_salto_vr else ""))
            ws10.cell(nr, 10, 0)
            existing_10.add(key10)
            agregados_10 += 1

    if agregados_10 > 0 and "10_CAZADOR_Y_EMBUDO" in wb.sheetnames and "10B_ESPEJO_CAZADOR_TACTICO" in wb.sheetnames:
        ws10 = wb["10_CAZADOR_Y_EMBUDO"]
        ws10b = wb["10B_ESPEJO_CAZADOR_TACTICO"]
        agg: Dict[str, Dict[str, Any]] = {}
        for r in range(5, ws10.max_row + 1):
            m = normalize_coin(ws10.cell(r, 2).value)
            if not m:
                continue
            cat = str(ws10.cell(r, 3).value or "").strip().upper()
            f_s = str(ws10.cell(r, 1).value or "")[:10]
            rec = agg.setdefault(m, {"v": 0, "a": 0, "r": 0, "f1": f_s, "f2": f_s})
            if cat == "VERDE":
                rec["v"] += 1
            elif cat == "AMARILLA":
                rec["a"] += 1
            elif cat == "ROJA":
                rec["r"] += 1
            if f_s and (not rec["f1"] or f_s < rec["f1"]):
                rec["f1"] = f_s
            if f_s and (not rec["f2"] or f_s > rec["f2"]):
                rec["f2"] = f_s

        for r in range(5, ws10b.max_row + 1):
            m = normalize_coin(ws10b.cell(r, 2).value)
            if not m:
                continue
            if m in agg:
                v_c = max(int(safe_float(ws10b.cell(r, 4).value, 0)), agg[m]["v"])
                a_c = max(int(safe_float(ws10b.cell(r, 5).value, 0)), agg[m]["a"])
                r_c = max(int(safe_float(ws10b.cell(r, 6).value, 0)), agg[m]["r"])
                ws10b.cell(r, 3, v_c + a_c + r_c)
                ws10b.cell(r, 4, v_c)
                ws10b.cell(r, 5, a_c)
                ws10b.cell(r, 6, r_c)
                if agg[m]["f2"]:
                    ws10b.cell(r, 8, agg[m]["f2"])
                    f1_val = str(ws10b.cell(r, 7).value or agg[m]["f1"])[:10]
                    try:
                        d1 = datetime.strptime(f1_val, "%Y-%m-%d")
                        d2 = datetime.strptime(agg[m]["f2"][:10], "%Y-%m-%d")
                        ws10b.cell(r, 9, max(0, (d2 - d1).days))
                    except Exception:
                        pass

    if agregados_10 > 0:
        logger.info("Encadenados %d registros nuevos desde JSONs hacia 10_CAZADOR_Y_EMBUDO y 10B_ESPEJO.", agregados_10)
    return agregados_10


# ==============================================================================
# ESLABON 2: REPARACION MOTOR PATRONES + SYNC/DEPURACION HOJAS 3, 4 Y 5
# ==============================================================================
def reparar_formulas_motor_patrones(wb: openpyxl.Workbook) -> int:
    if "1_MOTOR_PATRONES_ACUMULATIVO" not in wb.sheetnames:
        return 0
    ws = wb["1_MOTOR_PATRONES_ACUMULATIVO"]
    last_data_row = max(32, ws.max_row)
    specs = {
        7: ("N", "P3: STOP_HUNT_Y_REBOTE_5M"),
        8: ("N", "P2: COMPRESION_BB_EXTREMA"),
        9: ("N", "P6: IGNICION_VOLUMEN_5M"),
        10: ("J", "SÍ"),
        11: ("J", "NO"),
        13: ("K", "ROJA_DIRECTA"),
    }
    fixed = 0
    for row_idx, (col_letter, needle) in specs.items():
        cell = ws.cell(row_idx, 8)
        target_formula = (
            f'=IF(B{row_idx}>0, _xlfn.AGGREGATE(16, 6, '
            f'$V$32:$V${last_data_row}/ISNUMBER(SEARCH("{needle}", ${col_letter}$32:${col_letter}${last_data_row})), 0.5), 0)'
        )
        if cell.value != target_formula:
            cell.value = target_formula
            fixed += 1
    if fixed > 0:
        logger.info("Reparadas %d fórmulas de mediana (#VALUE! -> AGGREGATE) en 1_MOTOR_PATRONES_ACUMULATIVO.", fixed)
    return fixed


def sincronizar_hojas_3_4_5_desde_cazador(
    wb: openpyxl.Workbook,
    df_reg: pd.DataFrame,
    depurar_verdes_sin_pase: bool = DEPURAR_VERDES_SIN_PASE,
) -> Dict[str, int]:
    res = {"agregadas_3": 0, "depuradas_3": 0, "agregadas_4a": 0, "agregadas_5a": 0}
    if df_reg is None or df_reg.empty:
        return res

    df = df_reg.copy()
    if "Moneda_Norm" not in df.columns:
        if "Moneda" not in df.columns:
            return res
        df["Moneda_Norm"] = df["Moneda"].apply(normalize_coin)
    df = df[df["Moneda_Norm"] != ""]
    if df.empty:
        return res

    if "Cat_Norm" not in df.columns:
        df["Cat_Norm"] = df.get("Catalogación", "").astype(str).str.strip().str.upper()
    if "Fecha_dt" not in df.columns:
        df["Fecha_dt"] = pd.to_datetime(df.get("Fecha"), errors="coerce")
    df["Fecha_S"] = df["Fecha_dt"].dt.strftime("%Y-%m-%d").fillna("")
    df["Hora_S"] = df["Hora"].astype(str).str.strip() if "Hora" in df.columns else ""
    pase_col = "¿Pasó a Pre-Exp / Gan?"
    df["Pase_SI"] = (
        df[pase_col].astype(str).str.upper().str.startswith(("SÍ", "SI"))
        if pase_col in df.columns
        else False
    )
    df["Max_Sub_Pct"] = df["Máx. Subida (%)"].apply(normalizar_max_subida_pct) if "Máx. Subida (%)" in df.columns else 0.0
    df["Precio_Ini"] = pd.to_numeric(df["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df.columns else 0.0

    by_coin: Dict[str, Dict[str, Any]] = {}
    for m, grp in df.groupby("Moneda_Norm"):
        sub = grp.sort_values(["Fecha_dt", "Hora_S"])
        v_cnt = int((sub["Cat_Norm"] == "VERDE").sum())
        a_cnt = int((sub["Cat_Norm"] == "AMARILLA").sum())
        r_cnt = int((sub["Cat_Norm"] == "ROJA").sum())
        max_sub = round(float(sub["Max_Sub_Pct"].max()), 2)
        f_v = sub[sub["Cat_Norm"] == "VERDE"]["Fecha_S"].iloc[0] if v_cnt > 0 else ""
        f_a = sub[sub["Cat_Norm"] == "AMARILLA"]["Fecha_S"].iloc[0] if a_cnt > 0 else ""
        f_r = sub[sub["Cat_Norm"] == "ROJA"]["Fecha_S"].iloc[0] if r_cnt > 0 else ""
        dias = 0
        try:
            if pd.notna(sub["Fecha_dt"].iloc[0]) and pd.notna(sub["Fecha_dt"].iloc[-1]):
                dias = max(0, (sub["Fecha_dt"].iloc[-1] - sub["Fecha_dt"].iloc[0]).days)
        except Exception:
            pass
        by_coin[m] = {
            "total_regs": len(sub), "v_cnt": v_cnt, "a_cnt": a_cnt, "r_cnt": r_cnt,
            "f1": sub["Fecha_S"].iloc[0], "c1": sub["Cat_Norm"].iloc[0],
            "fu": sub["Fecha_S"].iloc[-1], "hu": sub["Hora_S"].iloc[-1], "cu": sub["Cat_Norm"].iloc[-1],
            "p_ini": float(sub["Precio_Ini"].iloc[0]), "max_sub": max_sub,
            "f_v": f_v, "f_a": f_a, "f_r": f_r,
            "seq": "->".join(dict.fromkeys([c for c in sub["Cat_Norm"].tolist() if c in ("VERDE", "AMARILLA", "ROJA")])),
            "gano_8": "SI" if max_sub >= 8.0 else "NO",
            "gano_155": "SI" if max_sub >= 15.5 else "NO",
            "estado": "GANADORA" if max_sub >= 8.0 else "PENDIENTE",
            "dias": dias,
        }

    # 1) 3_VERDES_ANALISIS
    tiene_pase_col = pase_col in df.columns
    if "3_VERDES_ANALISIS" in wb.sheetnames and tiene_pase_col:
        ws3 = wb["3_VERDES_ANALISIS"]
        pase_si_set = {m for m in df[df["Pase_SI"]]["Moneda_Norm"].unique() if m}
        max_c3 = ws3.max_column

        existing_3 = {normalize_coin(ws3.cell(r, 1).value) for r in range(14, ws3.max_row + 1)}
        existing_3.discard("")
        missing_3 = sorted([m for m in pase_si_set if m not in existing_3])
        r_next = ws3.max_row + 1
        for m in missing_3:
            info = by_coin[m]
            vals = [
                m, info["seq"] or "VERDE", info["f_v"] or info["f1"], info["estado"],
                info["p_ini"], info["p_ini"], 0.0, 0.0, None, None, None,
                info["total_regs"], 1 if info["gano_8"] == "SI" else 0, "Sincronizado Cazador Táctico",
                None, None, None, "NUEVA_SYNC_CAZADOR", info["cu"], None,
                info["v_cnt"], info["a_cnt"], info["r_cnt"], info["max_sub"],
                "SÍ" if info["a_cnt"] > 0 else "NO", "SÍ" if info["r_cnt"] > 0 else "NO",
                info["f1"], info["dias"],
            ]
            for c, v in enumerate(vals, start=1):
                ws3.cell(r_next, c, v)
            r_next += 1
        res["agregadas_3"] = len(missing_3)

        if depurar_verdes_sin_pase and pase_si_set:
            kept_3: List[List[Any]] = []
            removed_3 = 0
            for r in range(14, ws3.max_row + 1):
                m_raw = ws3.cell(r, 1).value
                if not m_raw or str(m_raw).strip() == "":
                    continue
                m = normalize_coin(m_raw)
                if m and m in pase_si_set:
                    kept_3.append([ws3.cell(r, c).value for c in range(1, max_c3 + 1)])
                else:
                    removed_3 += 1
            if removed_3 > 0:
                old_cnt = ws3.max_row - 13
                for idx, row_vals in enumerate(kept_3):
                    rr = 14 + idx
                    for c, v in enumerate(row_vals, start=1):
                        ws3.cell(rr, c, v)
                if old_cnt > len(kept_3):
                    ws3.delete_rows(14 + len(kept_3), old_cnt - len(kept_3))
                res["depuradas_3"] = removed_3

        last_3 = max(14, ws3.max_row)
        total_3 = max(0, last_3 - 13)
        ws3["B6"] = f"=COUNTA(A14:A{last_3})"
        ws3["B7"] = f'=COUNTIF(S14:S{last_3},"VERDE")'
        ws3["B8"] = f'=COUNTIF(Y14:Y{last_3},"SÍ")'
        ws3["B9"] = f'=COUNTIF(Z14:Z{last_3},"SÍ")'
        ws3["B10"] = f'=COUNTIF(W14:W{last_3},">0")'
        ws3["A1"] = f"ANÁLISIS SEMÁFORO 🟢 VERDE • ESPEJO CAZADOR TÁCTICO ({total_3} MONEDAS SPOT PURAS DEPURADAS)"

    # 2) 4_AMARILLAS_ANALISIS (Bloque A)
    if "4_AMARILLAS_ANALISIS" in wb.sheetnames:
        ws4 = wb["4_AMARILLAS_ANALISIS"]
        b_hdr = next((r for r in range(14, ws4.max_row + 1) if str(ws4.cell(r, 1).value or "").upper().startswith("3. BLOQUE B")), None)
        if b_hdr:
            existing_4 = {normalize_coin(ws4.cell(r, 1).value) for r in range(14, b_hdr - 1)}
            existing_4.discard("")
            missing_4 = sorted([m for m in df[df["Cat_Norm"] == "AMARILLA"]["Moneda_Norm"].unique() if m and m not in existing_4])
            if missing_4:
                ins = b_hdr - 1
                ws4.insert_rows(ins, amount=len(missing_4))
                for i, m in enumerate(missing_4):
                    info = by_coin[m]
                    v_antes = "SI" if (info["f_v"] and info["f_a"] and info["f_v"] < info["f_a"]) else "NO"
                    vals = [
                        m, "VALIDA_VERDE_PREVIO" if v_antes == "SI" else "NUEVA_AMARILLA_CAZADOR",
                        "Pasó por VERDE antes de 1ra AMARILLA" if v_antes == "SI" else f"Detectada como {info['c1']} (sync Cazador 13)",
                        "SI" if info["v_cnt"] > 0 else "NO", v_antes, "SI" if info["v_cnt"] > 0 else "NO",
                        "SI" if info["r_cnt"] > 0 else "NO", info["estado"], 0.0, info["max_sub"],
                        info["gano_8"], info["gano_155"], "SYNC_13_AMARILLAS_POR_DIA",
                        info["total_regs"], info["f1"], info["c1"], info["f_a"],
                        info["fu"], info["hu"], info["cu"], info["seq"],
                        "EN_CAZADOR", None, None, 1 if info["gano_8"] == "SI" else 0, info["max_sub"],
                    ]
                    for c, v in enumerate(vals, start=1):
                        ws4.cell(ins + i, c, v)
                last_4a = ins + len(missing_4) - 1
                start_4b = b_hdr + len(missing_4) + 2
                last_4b = ws4.max_row
                ws4["B6"] = f"=COUNTA(A14:A{last_4a})"
                ws4["B7"] = f'=COUNTIF(B14:B{last_4a},"VALIDA_VERDE_PREVIO")'
                ws4["B8"] = f'=COUNTIF(G14:G{last_4a},"SI")'
                ws4["B9"] = f'=COUNTIF(H14:H{last_4a},"GANADORA")'
                ws4["B10"] = f"=COUNTA(A{start_4b}:A{last_4b})"
                ws4["A1"] = f"ANÁLISIS SEMÁFORO 🟡 AMARILLO • RESORTE PISO Y TRANSICIÓN A ROJA ({last_4a - 13} HISTÓRICAS + {max(0, last_4b - start_4b + 1)} ACTIVAS)"
                res["agregadas_4a"] = len(missing_4)

    # 3) 5_ROJAS_Y_COMPRIMIDAS (Bloque A)
    if "5_ROJAS_Y_COMPRIMIDAS" in wb.sheetnames:
        ws5 = wb["5_ROJAS_Y_COMPRIMIDAS"]
        b5_hdr = next((r for r in range(15, ws5.max_row + 1) if str(ws5.cell(r, 1).value or "").upper().startswith("3. BLOQUE B")), None)
        if b5_hdr:
            existing_5 = {normalize_coin(ws5.cell(r, 1).value) for r in range(15, b5_hdr - 1)}
            existing_5.discard("")
            missing_5 = sorted([m for m in df[df["Cat_Norm"] == "ROJA"]["Moneda_Norm"].unique() if m and m not in existing_5])
            if missing_5:
                ins = b5_hdr - 1
                ws5.insert_rows(ins, amount=len(missing_5))
                for i, m in enumerate(missing_5):
                    info = by_coin[m]
                    if info["v_cnt"] > 0 and info["a_cnt"] > 0:
                        patron, accion, c3 = "3_PROCESOS (V->A->R)", "PRIORIDAD_ROJA_VALIDA", "SI"
                    elif info["v_cnt"] > 0:
                        patron, accion, c3 = "ROJA_DESDE_VERDE (V->R)", "PRIORIDAD_ROJA_VALIDA", "NO"
                    elif info["a_cnt"] > 0:
                        patron, accion, c3 = "ROJA_DESDE_AMARILLA (A->R)", "PRIORIDAD_ROJA_VALIDA", "NO"
                    else:
                        patron = "ROJA_DIRECTA_CON_ROTACION" if info["total_regs"] >= 2 else "INVESTIGACION_ROJA_DIRECTA"
                        accion, c3 = "VIGILANCIA_COMPRESION", "NO"
                    vals = [
                        m, patron, accion, c3,
                        "SI" if info["v_cnt"] > 0 else "NO", "SI" if info["a_cnt"] > 0 else "NO",
                        info["estado"], 0.0, info["max_sub"], info["gano_8"], info["gano_155"],
                        None, None, None, None, None,
                        info["total_regs"], info["r_cnt"], info["f1"], info["c1"], info["f_r"],
                        info["fu"], info["hu"], info["cu"], info["seq"],
                        "EN_CAZADOR", None, None, 1 if info["gano_8"] == "SI" else 0, info["max_sub"],
                    ]
                    for c, v in enumerate(vals, start=1):
                        ws5.cell(ins + i, c, v)
                last_5a = ins + len(missing_5) - 1
                start_5b = b5_hdr + len(missing_5) + 2
                last_5b = ws5.max_row
                ws5["B6"] = f"=COUNTA(A15:A{last_5a})"
                ws5["C6"] = f'=COUNTIF(G15:G{last_5a},"GANADORA")'
                ws5["B7"] = f'=COUNTIF(B15:B{last_5a},"*3_PROCESOS*")'
                ws5["C7"] = f'=COUNTIFS(B15:B{last_5a},"*3_PROCESOS*",G15:G{last_5a},"GANADORA")'
                ws5["B8"] = f'=COUNTIF(B15:B{last_5a},"*ROJA_DESDE_VERDE*")'
                ws5["C8"] = f'=COUNTIFS(B15:B{last_5a},"*ROJA_DESDE_VERDE*",G15:G{last_5a},"GANADORA")'
                ws5["B9"] = f'=COUNTIF(B15:B{last_5a},"*ROJA_DESDE_AMARILLA*")'
                ws5["C9"] = f'=COUNTIFS(B15:B{last_5a},"*ROJA_DESDE_AMARILLA*",G15:G{last_5a},"GANADORA")'
                ws5["B10"] = f'=COUNTIF(B15:B{last_5a},"*ROJA_DIRECTA_CON_ROTACION*")'
                ws5["C10"] = f'=COUNTIFS(B15:B{last_5a},"*ROJA_DIRECTA_CON_ROTACION*",G15:G{last_5a},"GANADORA")'
                ws5["C11"] = f'=COUNTIF(P{start_5b}:P{last_5b},"EN_PREGATILLO_5M_COMPRIMIDA")'
                ws5["A1"] = f"ANÁLISIS SEMÁFORO 🔴 ROJO Y TRANSICIÓN A MONEDAS COMPRIMIDAS ({last_5a - 14} HISTÓRICAS + {max(0, last_5b - start_5b + 1)} ACTIVAS)"
                res["agregadas_5a"] = len(missing_5)

    if any(res.values()):
        logger.info(
            "Sync Hojas 3/4/5 -> 3_VERDES (+%d / -%d depuradas) | 4_AMARILLAS (+%d) | 5_ROJAS (+%d).",
            res["agregadas_3"], res["depuradas_3"], res["agregadas_4a"], res["agregadas_5a"]
        )
    return res


def obtener_rojas_ultimo_corte(df_reg: pd.DataFrame, caz_coins: set) -> Tuple[str, List[str]]:
    if df_reg is None or df_reg.empty or "Cat_Norm" not in df_reg.columns:
        return "", []
    df_r = df_reg[df_reg["Cat_Norm"] == "ROJA"].copy()
    if df_r.empty:
        return "", []
    if caz_coins:
        df_r = df_r[df_r["Moneda_Norm"].isin(caz_coins)]
    if df_r.empty:
        return "", []
    df_r["Fecha_dt"] = pd.to_datetime(df_r["Fecha_dt"], errors="coerce")
    df_valid_dt = df_r[df_r["Fecha_dt"].notna()]
    if not df_valid_dt.empty:
        max_dt = df_valid_dt["Fecha_dt"].max()
        corte_str = max_dt.strftime("%Y-%m-%d")
        sub_hoy = df_valid_dt[df_valid_dt["Fecha_dt"].dt.strftime("%Y-%m-%d") == corte_str]
        coins: List[str] = []
        seen: Set[str] = set()
        for m in sub_hoy["Moneda_Norm"].tolist():
            mc = normalize_coin(m)
            if mc and mc not in seen:
                seen.add(mc)
                coins.append(mc)
        return corte_str, coins
    return "", []


# ==============================================================================
# CLIENTE BINANCE SPOT Y ESCANEO TECNICO
# ==============================================================================
class BinanceSpotClient:
    def __init__(self, base_url: str = "https://api.binance.com", retries: int = 2, backoff: float = 0.4, timeout: int = 8):
        endpoints = [base_url.strip().rstrip("/"), "https://data-api.binance.vision", "https://api1.binance.com"]
        self.endpoints: List[str] = []
        for ep in endpoints:
            if ep and ep not in self.endpoints:
                self.endpoints.append(ep)
        self.retries = retries
        self.backoff = backoff
        self.timeout = timeout

    def _get_json(self, path: str, params: Optional[Dict[str, Any]] = None) -> Any:
        query = f"?{urllib.parse.urlencode(params)}" if params else ""
        last_exc: Optional[Exception] = None
        for ep in self.endpoints:
            url = f"{ep}{path}{query}"
            for attempt in range(1, self.retries + 1):
                try:
                    req = urllib.request.Request(url, headers={"User-Agent": "bot_pre_explosion_v3_sync/5.8", "Accept": "application/json"})
                    with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                        return json.loads(resp.read().decode("utf-8"))
                except HTTPError as exc:
                    last_exc = exc
                    if exc.code in (451, 403):
                        break
                    if attempt < self.retries:
                        wait_s = self.backoff * attempt * (2.0 if exc.code == 429 else 1.0)
                        if exc.code == 429:
                            ra = exc.headers.get("Retry-After") if exc.headers else None
                            if ra and str(ra).isdigit():
                                wait_s = max(wait_s, float(ra))
                        time.sleep(wait_s)
                except Exception as exc:
                    last_exc = exc
                    if attempt < self.retries:
                        time.sleep(self.backoff * attempt)
        assert last_exc is not None
        raise last_exc

    def get_all_24h_tickers(self) -> Dict[str, Dict[str, float]]:
        data = self._get_json("/api/v3/ticker/24hr")
        out: Dict[str, Dict[str, float]] = {}
        for item in data:
            sym = str(item.get("symbol", "")).upper()
            if sym.endswith("USDT"):
                base = sym[:-4]
                last_p = safe_float(item.get("lastPrice"), 0.0)
                if last_p <= 0:
                    continue
                out[base] = {
                    "symbol": sym,
                    "lastPrice": last_p,
                    "openPrice": safe_float(item.get("openPrice"), 0.0),
                    "highPrice": safe_float(item.get("highPrice"), 0.0),
                    "lowPrice": safe_float(item.get("lowPrice"), 0.0),
                    "priceChangePercent": safe_float(item.get("priceChangePercent"), 0.0),
                    "quoteVolume": safe_float(item.get("quoteVolume"), 0.0),
                }
        return out

    def get_klines(self, symbol: str, interval: str, limit: int = 100) -> List[List[Any]]:
        return self._get_json("/api/v3/klines", {"symbol": symbol, "interval": interval, "limit": limit})

    def get_orderbook(self, symbol: str, limit: int = 30) -> Dict[str, Any]:
        return self._get_json("/api/v3/depth", {"symbol": symbol, "limit": limit})


def obtener_estado_btc_vivo(tickers_24h: Dict[str, Dict[str, float]], client: Optional[BinanceSpotClient] = None) -> Dict[str, Any]:
    btc_t = tickers_24h.get("BTC", {})
    precio = safe_float(btc_t.get("lastPrice"), 0.0)
    var_24h_raw = btc_t.get("priceChangePercent")
    var_24h = round(safe_float(var_24h_raw, 0.0), 2) if var_24h_raw is not None else None
    if precio <= 0:
        return {
            "btc_live_ok": False,
            "btc_ticker_ok": False,
            "btc_status": "ERROR_API_TICKER",
            "btc_precio_vivo": None,
            "btc_var_24h_pct": None,
            "btc_var_5m_pct": None,
            "btc_vela_utc": None,
        }

    var_5m: Optional[float] = None
    vela_utc: Optional[str] = None
    status = "OK_24H_ONLY"
    live_ok = False

    if client is not None:
        try:
            kl = client.get_klines("BTCUSDT", "5m", limit=3)
            if len(kl) >= 2:
                prev_close = float(kl[-2][4])
                curr_close = float(kl[-1][4])
                close_time_ms = int(kl[-1][6])
                vela_dt = datetime.fromtimestamp(close_time_ms / 1000.0, tz=timezone.utc)
                vela_utc = vela_dt.isoformat()
                if prev_close > 0:
                    var_5m = round(((curr_close - prev_close) / prev_close) * 100.0, 3)
                    lag_s = (datetime.now(timezone.utc) - vela_dt).total_seconds()
                    if lag_s > 600:
                        status = "STALE_DATA"
                        live_ok = False
                    else:
                        status = "OK"
                        live_ok = True
            else:
                status = "ERROR_KLINES_VACIO"
        except Exception as exc:
            logger.warning("Error obteniendo BTC 5m en vivo: %s", exc)
            status = "ERROR_API_5M"

    return {
        "btc_live_ok": live_ok,
        "btc_ticker_ok": True,
        "btc_status": status,
        "btc_precio_vivo": precio,
        "btc_var_24h_pct": var_24h,
        "btc_var_5m_pct": var_5m,
        "btc_vela_utc": vela_utc,
    }


def analizar_simbolo_tecnico(client: BinanceSpotClient, symbol: str, ticker_24h: Optional[Dict[str, float]] = None) -> Dict[str, Any]:
    t = ticker_24h or {}
    precio_actual = safe_float(t.get("lastPrice"), 0.0)
    cambio_24h = safe_float(t.get("priceChangePercent"), 0.0)
    vol_24h = safe_float(t.get("quoteVolume"), 0.0)
    tf_data: Dict[str, Dict[str, Any]] = {}
    taker_buy_5m_real_pct: Optional[float] = None

    for tf in TIMEFRAMES:
        klines = client.get_klines(symbol, tf, limit=105)
        klines_closed = klines[:-1] if len(klines) > 25 else klines
        closes = [float(k[4]) for k in klines_closed]
        highs = [float(k[2]) for k in klines_closed]
        lows = [float(k[3]) for k in klines_closed]
        vols = [float(k[5]) for k in klines_closed]
        avg_vol = (sum(vols[:-1]) / len(vols[:-1])) if len(vols) > 10 else 0.0
        vol_ratio: Optional[float] = (vols[-1] / avg_vol) if (vols and avg_vol > 0) else None
        if tf == "5m" and klines_closed:
            last_k = klines_closed[-1]
            if len(last_k) >= 10:
                base_vol = safe_float(last_k[5], 0.0)
                taker_base = safe_float(last_k[9], 0.0)
                if base_vol > 0:
                    taker_buy_5m_real_pct = round(max(0.0, min(100.0, (taker_base / base_vol) * 100.0)), 1)
        if precio_actual <= 0 and closes:
            precio_actual = closes[-1]
        tf_data[tf] = {
            "ma7": sma(closes, 7),
            "ma25": sma(closes, 25),
            "ma99": sma(closes, 99),
            "ema25": ema_latest(closes, 25),
            "rsi14": rsi_latest(closes, 14),
            "macd": macd_latest(closes),
            "bollinger": bollinger_latest(closes, 20, 2.0),
            "supertrend": supertrend_latest(highs, lows, closes),
            "vol_ratio": round(vol_ratio, 2) if vol_ratio is not None else None,
        }

    try:
        ob = analizar_libro_ordenes(client.get_orderbook(symbol, limit=30), precio_actual)
    except Exception as exc:
        logger.warning("Orderbook no disponible para %s (%s); se continúa con klines.", symbol, exc)
        ob = {"muro_soporte": None, "muro_resistencia": None, "imbalance_bid_ask": 1.0, "taker_buy_pct": None, "precio_referencia": precio_actual}

    soporte_ref = ob["muro_soporte"]["precio"] if ob["muro_soporte"] else tf_data.get("4h", {}).get("ma25")
    cebos = calcular_niveles_escalonados(precio_actual, soporte_ref)
    rsi_1h = tf_data.get("1h", {}).get("rsi14")
    vol_1h = safe_float(tf_data.get("1h", {}).get("vol_ratio"), 0.0)
    st_4h = tf_data.get("4h", {}).get("supertrend")

    al_pts, al_txt = calcular_alineacion_5m(precio_actual, cambio_24h, tf_data, ob)
    bb_1h_raw = tf_data.get("1h", {}).get("bollinger", {}).get("width_pct")
    vol_5m_raw = tf_data.get("5m", {}).get("vol_ratio")
    taker_raw = taker_buy_5m_real_pct if taker_buy_5m_real_pct is not None else ob.get("taker_buy_pct")

    es_neutro = es_relleno_neutro_5m(bb_1h_raw, vol_5m_raw, taker_raw)
    dato_5m_ok = (bb_1h_raw is not None) and (vol_5m_raw is not None) and (taker_raw is not None) and (not es_neutro)

    bb_1h_val = safe_float(bb_1h_raw, 0.0) if bb_1h_raw is not None else 0.0
    vol_5m_mult = safe_float(vol_5m_raw, 0.0) if vol_5m_raw is not None else 0.0
    taker_buy_pct = safe_float(taker_raw, 0.0) if taker_raw is not None else 0.0

    salto_vr = detectar_salto_verde_a_rojo(
        catalogacion="VERDE_COMPRIMIDA" if (0.0 < bb_1h_val <= MAX_BB_1H_COMPRESION_PCT) else "MONITOREO",
        bb_1h=bb_1h_val,
        vol_mult=vol_5m_mult,
        taker_buy_pct=taker_buy_pct,
        var_24h=cambio_24h,
        alineacion_pts=al_pts if dato_5m_ok else 0,
    ) if dato_5m_ok else False

    tipo_alerta = "MONITOREO"
    if salto_vr:
        tipo_alerta = "SALTO_VERDE_ROJO"
    elif abs(cambio_24h) >= SURGE_24H_THRESHOLD:
        tipo_alerta = "IMPULSO_24H_20PCT+"
    elif rsi_1h is not None and rsi_1h <= RSI_OVERSOLD and vol_1h >= 1.5:
        tipo_alerta = "SOBREVENTA_REBOTE_POTENCIAL"
    elif vol_1h >= VOLUME_SPIKE_RATIO and st_4h == "ALCISTA":
        tipo_alerta = "PRE_EXPLOSION_VOLUMEN"

    dash_url = construir_url_dashboard(symbol, precio_actual, cambio_24h)

    res = {
        "timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "symbol": symbol,
        "coin": symbol.replace("USDT", ""),
        "precio": precio_actual,
        "cambio_24h_pct": cambio_24h,
        "volumen_24h_usdt": vol_24h,
        "tipo_alerta": tipo_alerta,
        "salto_verde_rojo": salto_vr,
        "dato_5m_valido": dato_5m_ok,
        "alineacion_5m": al_txt if dato_5m_ok else "N/D",
        "alineacion_5m_pts": al_pts if dato_5m_ok else 0,
        "bb_1h": bb_1h_raw if dato_5m_ok else None,
        "vol_5m_mult": round(vol_5m_raw, 2) if (dato_5m_ok and vol_5m_raw is not None) else None,
        "taker_buy_pct": taker_raw if dato_5m_ok else None,
        "taker_buy_5m_real_pct": taker_buy_5m_real_pct if dato_5m_ok else None,
        "timeframes": tf_data,
        "libro_ordenes": ob,
        "cebos_limit": cebos,
        "dashboard_url": dash_url,
    }
    res["evaluacion_ia"] = evaluar_candidata_ia_spot(res)
    res["lectura_ia"] = generar_lectura_gemini(res)
    return res


# ==============================================================================
# TELEGRAM NOTIFIER (EXCEL + RESUMEN AL TOPICO 2464 CON MANEJO HTTP 429)
# ==============================================================================
class TelegramNotifier:
    def __init__(
        self,
        token: str,
        chat_id: str,
        thread_id: Optional[int] = DEFAULT_THREAD_ID,
        timeout: int = 30,
        max_retries: int = 4,
    ):
        self.token = token.strip()
        self.chat_id = chat_id.strip()
        self.thread_id = thread_id
        self.timeout = timeout
        self.max_retries = max_retries

    @property
    def enabled(self) -> bool:
        return bool(self.token and self.chat_id)

    def _base_payload(self) -> Dict[str, Any]:
        p: Dict[str, Any] = {"chat_id": self.chat_id}
        if self.thread_id is not None:
            p["message_thread_id"] = int(self.thread_id)
        return p

    @staticmethod
    def _extraer_retry_after(err_body: str, default_wait: int = 15) -> int:
        try:
            data = json.loads(err_body)
            ra = data.get("parameters", {}).get("retry_after")
            if ra is not None:
                return max(2, int(ra)) + 2
        except Exception:
            pass
        m = re.search(r"retry after\s+(\d+)", err_body, flags=re.IGNORECASE)
        if m:
            return max(2, int(m.group(1))) + 2
        return default_wait

    def _request_with_retry(self, method: str, payload_bytes: bytes, content_type: str) -> bool:
        url = f"https://api.telegram.org/bot{self.token}/{method}"
        for attempt in range(1, self.max_retries + 1):
            req = urllib.request.Request(
                url,
                data=payload_bytes,
                headers={"Content-Type": content_type},
                method="POST",
            )
            try:
                with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                    resp.read()
                return True
            except HTTPError as exc:
                err_body = exc.read().decode("utf-8", errors="replace")
                if exc.code == 429 and attempt < self.max_retries:
                    wait_s = self._extraer_retry_after(err_body, default_wait=15)
                    logger.warning("Telegram 429 en %s; esperando %ss (%d/%d)...", method, wait_s, attempt, self.max_retries)
                    time.sleep(wait_s)
                    continue
                logger.warning("Telegram %s HTTPError %s (%d/%d): %s", method, exc.code, attempt, self.max_retries, err_body)
                return False
            except Exception as exc:
                if attempt < self.max_retries:
                    logger.warning("Error de red en Telegram %s (%s); reintento en 4s (%d/%d)...", method, exc, attempt, self.max_retries)
                    time.sleep(4)
                    continue
                logger.warning("Error final en Telegram %s: %s", method, exc)
                return False
        return False

    def send_document(self, file_path: Path, caption: str = "") -> bool:
        if not self.enabled or not file_path.exists():
            return False
        boundary = f"----BotPreExplosion{int(time.time()*1000)}"
        body = bytearray()
        fields = dict(self._base_payload())
        if caption:
            fields["caption"] = caption[:1024]
        for k, v in fields.items():
            body.extend(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{k}\"\r\n\r\n{v}\r\n".encode("utf-8"))
        file_bytes = file_path.read_bytes()
        body.extend(
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"document\"; filename=\"{file_path.name}\"\r\n"
            f"Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode("utf-8")
        )
        body.extend(file_bytes)
        body.extend(f"\r\n--{boundary}--\r\n".encode("utf-8"))
        return self._request_with_retry("sendDocument", bytes(body), f"multipart/form-data; boundary={boundary}")

    def send_message(self, text: str) -> bool:
        if not self.enabled or not text:
            return False
        payload = dict(self._base_payload())
        payload["text"] = text[:4096]
        payload["disable_web_page_preview"] = True
        return self._request_with_retry("sendMessage", json.dumps(payload).encode("utf-8"), "application/json")


def cargar_espejo_cazador(cazador_xlsx: Optional[Path], master_xlsx: Optional[Path] = None) -> Tuple[set, Dict[str, Dict[str, Any]], pd.DataFrame]:
    stats: Dict[str, Dict[str, Any]] = {}
    empty_cols = ["Moneda_Norm", "Cat_Norm", "Fecha_dt", "Precio Inicial ($)", "Var. 24h Detec. (%)", "Máx. Subida (%)"]
    candidate_cazador: Optional[Path] = None
    for cand in [
        cazador_xlsx,
        Path("HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx"),
        Path("HISTORICO_CAZADOR_TACTICO.xlsx"),
        Path("CAZADOR_TACTICO_PRECISION_V3.xlsx"),
    ]:
        if cand and cand.exists():
            candidate_cazador = cand
            break

    if candidate_cazador:
        cazador_xlsx = candidate_cazador

    if cazador_xlsx and cazador_xlsx.exists():
        try:
            df_reg = pd.read_excel(cazador_xlsx, sheet_name="3_REGISTRO_MAESTRO", header=3)
            df_reg["Moneda_Norm"] = df_reg["Moneda"].apply(normalize_coin)
            df_reg["Cat_Norm"] = df_reg["Catalogación"].astype(str).str.strip().str.upper()
            df_reg["Fecha_dt"] = pd.to_datetime(df_reg["Fecha"], errors="coerce")
            if "Máx. Subida (%)" not in df_reg.columns:
                df_reg["Máx. Subida (%)"] = 0.0
            valid = df_reg[df_reg["Moneda_Norm"] != ""]
            cazador_coins = set(valid["Moneda_Norm"].unique())
            for m, grp in valid.groupby("Moneda_Norm"):
                grp_s = grp.sort_values("Fecha_dt")
                stats[m] = {
                    "reps_cazador": int(len(grp_s)),
                    "veces_verde": int((grp_s["Cat_Norm"] == "VERDE").sum()),
                    "veces_amarilla": int((grp_s["Cat_Norm"] == "AMARILLA").sum()),
                    "veces_roja": int((grp_s["Cat_Norm"] == "ROJA").sum()),
                }
            return cazador_coins, stats, valid
        except Exception as exc:
            logger.warning("No se pudo leer Cazador externo (%s); se usa espejo interno de v12.", exc)

    if master_xlsx and master_xlsx.exists():
        xls = pd.ExcelFile(master_xlsx)
        rows_synth: List[Dict[str, Any]] = []
        if "10B_ESPEJO_CAZADOR_TACTICO" in xls.sheet_names:
            df_10b = pd.read_excel(xls, sheet_name="10B_ESPEJO_CAZADOR_TACTICO", header=3)
            for _, r in df_10b.iterrows():
                m = normalize_coin(r.get("Moneda"))
                if not m:
                    continue
                v_cnt = int(safe_float(r.get("Veces_VERDE"), 0))
                a_cnt = int(safe_float(r.get("Veces_AMARILLA"), 0))
                r_cnt = int(safe_float(r.get("Veces_ROJA"), 0))
                reps = int(safe_float(r.get("Reps_Cazador"), v_cnt + a_cnt + r_cnt))
                stats[m] = {
                    "reps_cazador": reps,
                    "veces_verde": v_cnt,
                    "veces_amarilla": a_cnt,
                    "veces_roja": r_cnt,
                }
                cat_dom = "ROJA" if r_cnt >= max(v_cnt, a_cnt) and r_cnt > 0 else ("AMARILLA" if a_cnt > v_cnt else "VERDE")
                max_sub_raw = r.get("Máx. Subida (%)", r.get("Max_Subida_Pct", 0.0))
                rows_synth.append({
                    "Moneda_Norm": m,
                    "Cat_Norm": cat_dom,
                    "Fecha_dt": pd.to_datetime(r.get("Ultima_Fecha_Cazador"), errors="coerce"),
                    "Precio Inicial ($)": 0.0,
                    "Var. 24h Detec. (%)": 0.0,
                    "Máx. Subida (%)": normalizar_max_subida_pct(max_sub_raw),
                })
        if "10_CAZADOR_Y_EMBUDO" in xls.sheet_names:
            df_10 = pd.read_excel(xls, sheet_name="10_CAZADOR_Y_EMBUDO", header=3)
            for _, r in df_10.iterrows():
                m = normalize_coin(r.get("Moneda"))
                if not m:
                    continue
                cat_s = str(r.get("Catalogación") or "VERDE").strip().upper()
                max_sub_raw = r.get("Máx. Subida (%)", r.get("Max_Subida_Pct", 0.0))
                rows_synth.append({
                    "Moneda_Norm": m,
                    "Cat_Norm": cat_s,
                    "Fecha_dt": pd.to_datetime(r.get("Fecha"), errors="coerce"),
                    "Precio Inicial ($)": safe_float(r.get("Precio Inicial ($)"), 0.0),
                    "Var. 24h Detec. (%)": 0.0,
                    "Máx. Subida (%)": normalizar_max_subida_pct(max_sub_raw),
                })
                if m not in stats:
                    stats[m] = {
                        "reps_cazador": 1,
                        "veces_verde": 1 if cat_s == "VERDE" else 0,
                        "veces_amarilla": 1 if cat_s == "AMARILLA" else 0,
                        "veces_roja": 1 if cat_s == "ROJA" else 0,
                    }
        df_out = pd.DataFrame(rows_synth) if rows_synth else pd.DataFrame(columns=empty_cols)
        return set(stats.keys()), stats, df_out

    return set(), {}, pd.DataFrame(columns=empty_cols)


# ==============================================================================
# ESLABON 3: ACTUALIZACION EN CADENA DE TODAS LAS HOJAS OPERATIVAS DEL EXCEL V12
# ==============================================================================
def actualizar_libro_en_vivo(
    wb: openpyxl.Workbook,
    caz_coins: set,
    caz_stats: Dict[str, Dict[str, Any]],
    df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]],
    json_ctx: Dict[str, Any],
    tech_map: Dict[str, Dict[str, Any]],
    btc_vivo: Optional[Dict[str, Any]] = None,
) -> Dict[str, int]:
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    ts_short = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    fecha_hoy = ahora_art().strftime("%Y-%m-%d")
    metrics = {
        "formulas_reparadas": 0,
        "agregadas_3": 0,
        "depuradas_3": 0,
        "agregadas_4a": 0,
        "agregadas_5a": 0,
        "rojas_depuradas": 0,
        "comprimidas_act": 0,
        "sl_tp_recalculados_5b": 0,
        "pregatillo_depuradas": 0,
        "pregatillo_act": 0,
        "seguimiento_rojas_5d": 0,
        "autopsia1_act": 0,
        "top10_act": 0,
    }

    metrics["formulas_reparadas"] = reparar_formulas_motor_patrones(wb)
    sync_345 = sincronizar_hojas_3_4_5_desde_cazador(wb, df_reg, depurar_verdes_sin_pase=DEPURAR_VERDES_SIN_PASE)
    metrics.update(sync_345)

    roja_coins = sorted([
        m for m in df_reg[df_reg["Cat_Norm"] == "ROJA"]["Moneda_Norm"].unique()
        if m and m in caz_coins
    ])
    corte_rojas_fecha, rojas_hoy = obtener_rojas_ultimo_corte(df_reg, caz_coins)
    fecha_corte_5b = corte_rojas_fecha or fecha_hoy

    # 1) 5_ROJAS_Y_COMPRIMIDAS (Bloque B)
    rojas_activas_count = 0
    if "5_ROJAS_Y_COMPRIMIDAS" in wb.sheetnames:
        ws5 = wb["5_ROJAS_Y_COMPRIMIDAS"]
        hdr_row_b = None
        for r in range(15, ws5.max_row + 1):
            if str(ws5.cell(r, 1).value or "").strip().upper() == "MONEDA":
                hdr_row_b = r
                break
        if hdr_row_b is not None:
            start_b = hdr_row_b + 1
            total_b = ws5.max_row - start_b + 1
            max_c5 = ws5.max_column
            kept_b: List[List[Any]] = []
            for r in range(start_b, ws5.max_row + 1):
                raw_m = ws5.cell(r, 1).value
                if raw_m is None or str(raw_m).strip() == "":
                    continue
                mon = normalize_coin(raw_m)
                if not mon or (caz_coins and mon not in caz_coins):
                    metrics["rojas_depuradas"] += 1
                    continue
                row_vals = [ws5.cell(r, c).value for c in range(1, max_c5 + 1)]
                row_vals[0] = mon
                if mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                    p_act = tickers_24h[mon]["lastPrice"]
                    sl_v, tp1_v, _ = calcular_niveles_spot(p_act)
                    row_vals[4] = p_act
                    row_vals[5] = round(tickers_24h[mon]["priceChangePercent"], 2)
                    if len(row_vals) > 12:
                        row_vals[12] = sl_v
                    if len(row_vals) > 13:
                        row_vals[13] = tp1_v
                kept_b.append(row_vals)

            rojas_activas_count = len(kept_b)
            if metrics["rojas_depuradas"] > 0 or rojas_activas_count > 0:
                for idx, row_vals in enumerate(kept_b):
                    target_r = start_b + idx
                    for c, val in enumerate(row_vals, start=1):
                        ws5.cell(target_r, c).value = val
                if total_b > rojas_activas_count:
                    ws5.delete_rows(start_b + rojas_activas_count, total_b - rojas_activas_count)
                ws5["A1"].value = re.sub(r"\+\s*\d+\s+ACTIVAS", f"+ {rojas_activas_count} ACTIVAS", str(ws5["A1"].value or ""))
                ws5["A11"].value = re.sub(r"\(\d+\s+monedas\)", f"({rojas_activas_count} monedas)", str(ws5["A11"].value or ""))
                ws5["B11"].value = rojas_activas_count
                title_b_r = hdr_row_b - 1
                ws5.cell(title_b_r, 1).value = re.sub(r"\d+\s+MONEDAS", f"{rojas_activas_count} MONEDAS", str(ws5.cell(title_b_r, 1).value or ""))

    # 2) 5B_COMPRIMIDAS_TRADER
    comprimidas_hoy_set: Set[str] = set()
    if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
        ws5b = wb["5B_COMPRIMIDAS_TRADER"]
        end_5b = 4
        for r in range(5, ws5b.max_row + 1):
            raw_m = str(ws5b.cell(r, 2).value or "").strip().upper()
            if not raw_m or raw_m.startswith("2.") or raw_m == "MONEDA":
                break
            end_5b = r
        total_5b = (end_5b - 5 + 1) if end_5b >= 5 else 0
        max_c5b = max(21, ws5b.max_column)

        prev_by_coin_5b: Dict[str, List[Any]] = {}
        for r in range(5, end_5b + 1):
            m_old = normalize_coin(ws5b.cell(r, 2).value)
            if m_old:
                prev_by_coin_5b[m_old] = [ws5b.cell(r, c).value for c in range(1, max_c5b + 1)]

        target_coins_5b: List[str] = rojas_hoy if rojas_hoy else list(prev_by_coin_5b.keys())

        kept_5b: List[List[Any]] = []
        for idx, mon in enumerate(target_coins_5b, start=1):
            if not mon or (caz_coins and mon not in caz_coins):
                continue
            comprimidas_hoy_set.add(mon)
            row_vals = list(prev_by_coin_5b.get(mon, [None] * max_c5b))
            if len(row_vals) < max_c5b:
                row_vals.extend([None] * (max_c5b - len(row_vals)))

            st = caz_stats.get(mon, {})
            row_vals[0] = idx
            row_vals[1] = mon
            row_vals[2] = f"SÍ • CAZADOR ({st.get('veces_verde', 0)}V/{st.get('veces_amarilla', 0)}A/{st.get('veces_roja', 0)}R)"

            p_act = safe_float(row_vals[6], 0.0)
            if mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                p_act = tickers_24h[mon]["lastPrice"]
                row_vals[6] = p_act
                metrics["comprimidas_act"] += 1
            elif p_act <= 0 and not df_reg.empty:
                sub_p = df_reg[df_reg["Moneda_Norm"] == mon]
                if not sub_p.empty and "Precio Inicial ($)" in sub_p.columns:
                    p_act = safe_float(sub_p["Precio Inicial ($)"].iloc[-1], 0.0)
                    row_vals[6] = p_act

            t_info = tech_map.get(mon, {})
            if t_info.get("dato_5m_valido"):
                bb_w = t_info.get("bb_1h")
                ob_r = t_info.get("libro_ordenes", {}).get("imbalance_bid_ask")
                al_5m = t_info.get("alineacion_5m")
                vol_5m = t_info.get("vol_5m_mult")
                tf15 = t_info.get("timeframes", {}).get("15m", {})
                tf5 = t_info.get("timeframes", {}).get("5m", {})
                macd_h = (tf5.get("macd") or {}).get("histogram")
                if bb_w is not None:
                    row_vals[3] = bb_w
                if ob_r is not None:
                    row_vals[8] = ob_r
                if al_5m and al_5m != "N/D":
                    row_vals[9] = al_5m
                if vol_5m is not None:
                    row_vals[12] = vol_5m
                if bb_w is not None:
                    row_vals[4] = round(max(10.0, min(99.0, 100.0 - (bb_w * 4.5))), 1)
                    if row_vals[5] is None:
                        row_vals[5] = round(max(10.0, min(99.0, 80.0 - (bb_w * 3.0) + (safe_float(vol_5m, 1.0) * 5.0))), 1)
                if row_vals[7] is None:
                    row_vals[7] = f"{int(safe_float(t_info.get('alineacion_5m_pts'), 0))}/4"
                if row_vals[10] is None and tf15.get("ma7") and tf15.get("ma25"):
                    row_vals[10] = "ALINEADA" if tf15["ma7"] >= tf15["ma25"] else "NUDO COMPRIMIDO"
                if row_vals[11] is None and macd_h is not None:
                    row_vals[11] = "HISTOGRAMA +" if macd_h > 0 else "NEUTRO / BAJISTA"
            else:
                if row_vals[3] is None:
                    row_vals[3] = "-"
                if row_vals[4] is None:
                    row_vals[4] = "-"
                if row_vals[5] is None:
                    row_vals[5] = "-"
                if row_vals[7] is None:
                    row_vals[7] = "N/D"
                if row_vals[8] is None:
                    row_vals[8] = "-"
                if row_vals[9] is None:
                    row_vals[9] = "N/D"
                if row_vals[10] is None:
                    row_vals[10] = "SIN ESCANEO 5M"
                if row_vals[11] is None:
                    row_vals[11] = "N/D"

            if p_act > 0 and len(row_vals) >= 18:
                sl_v, tp1_v, tp2_v = calcular_niveles_spot(p_act)
                row_vals[15] = sl_v
                row_vals[16] = tp1_v
                row_vals[17] = tp2_v
                metrics["sl_tp_recalculados_5b"] += 1

            if len(row_vals) >= 21:
                row_vals[20] = f"CORTE VIVO {fecha_corte_5b} • ROJA CAZADOR"
            kept_5b.append(row_vals)

        for idx, row_vals in enumerate(kept_5b):
            target_r = 5 + idx
            for c, val in enumerate(row_vals, start=1):
                ws5b.cell(target_r, c).value = val
        if total_5b > len(kept_5b):
            ws5b.delete_rows(5 + len(kept_5b), total_5b - len(kept_5b))

        ws5b["A2"].value = (
            f"{len(kept_5b)} altcoins candidatas del corte vivo de compresión/Pre-Gatillo 5m "
            f"(HOY: {fecha_hoy} • Corte Cazador: {fecha_corte_5b} • Actualizado: {ts_short}) • "
            f"Ver historial diario de cada Roja en 5D_SEGUIMIENTO_ROJAS_DIARIO y 15_COMPRIMIDAS_SEG_CONTINUO."
        )

    # 3) 5D_SEGUIMIENTO_ROJAS_DIARIO
    if "5D_SEGUIMIENTO_ROJAS_DIARIO" in wb.sheetnames and df_reg is not None and not df_reg.empty:
        ws5d = wb["5D_SEGUIMIENTO_ROJAS_DIARIO"]
        df_r_all = df_reg[df_reg["Cat_Norm"] == "ROJA"].copy()
        if caz_coins:
            df_r_all = df_r_all[df_r_all["Moneda_Norm"].isin(caz_coins)]
        if not df_r_all.empty:
            df_r_all["Fecha_dt"] = pd.to_datetime(df_r_all["Fecha_dt"], errors="coerce")
            df_r_all["Fecha_S"] = df_r_all["Fecha_dt"].dt.strftime("%Y-%m-%d").fillna(fecha_hoy)
            df_r_all["Precio_Det"] = pd.to_numeric(df_r_all["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df_r_all.columns else 0.0
            df_r_all["Max_Sub_Pct"] = df_r_all["Máx. Subida (%)"].apply(normalizar_max_subida_pct) if "Máx. Subida (%)" in df_r_all.columns else 0.0

            roja_counts = df_r_all["Moneda_Norm"].value_counts().to_dict()
            max_by_coin = df_r_all.groupby("Moneda_Norm")["Max_Sub_Pct"].max().to_dict()

            df_r_all = df_r_all.sort_values(["Fecha_dt", "Moneda_Norm"], ascending=[False, True])
            old_rows_5d = max(0, ws5d.max_row - 4)

            row_idx = 5
            for _, rr in df_r_all.iterrows():
                mon = normalize_coin(rr["Moneda_Norm"])
                if not mon:
                    continue
                f_str = str(rr["Fecha_S"])[:10]
                veces_h = int(roja_counts.get(mon, 1))
                p_det = round(float(rr["Precio_Det"]), 8)
                sub_pct = round(float(rr["Max_Sub_Pct"]), 2)
                max_hist = round(float(max_by_coin.get(mon, sub_pct)), 2)

                if sub_pct >= WIN_THRESHOLD_PCT:
                    est_gan = "GANADORA (>= +8%)"
                    diag_fr = "ROJA CON IMPULSO / GANADORA"
                elif max_hist >= WIN_THRESHOLD_PCT:
                    est_gan = "GANADORA EN OTRA FECHA (>= +8%)"
                    diag_fr = "ROJA CON IMPULSO / GANADORA"
                else:
                    est_gan = "SIN CONVERSIÓN / FALSO ROJO"
                    diag_fr = "FALSO ROJO / SIN IMPULSO"

                en_pregatillo = (mon in comprimidas_hoy_set and f_str == fecha_corte_5b)
                pasa_5m = "SÍ — EN PRE-GATILLO 5M" if en_pregatillo else "NO EN CORTE VIVO 5M"
                estado_graf = f"LISTA/EN PRE-GATILLO 5M ({fecha_hoy})" if en_pregatillo else "HISTÓRICO ROJA (SIN PASE ACTIVO A 5M)"

                ws5d.cell(row_idx, 1, f_str)
                ws5d.cell(row_idx, 2, mon)
                ws5d.cell(row_idx, 3, veces_h)
                ws5d.cell(row_idx, 4, p_det)
                ws5d.cell(row_idx, 5, sub_pct)
                ws5d.cell(row_idx, 6, est_gan)
                ws5d.cell(row_idx, 7, diag_fr)
                ws5d.cell(row_idx, 8, pasa_5m)
                ws5d.cell(row_idx, 9, estado_graf)
                row_idx += 1

            total_5d = row_idx - 5
            if old_rows_5d > total_5d:
                ws5d.delete_rows(row_idx, old_rows_5d - total_5d)

            ws5d["A1"].value = (
                f"SEGUIMIENTO DIARIO COMPLETO DE MONEDAS ROJAS "
                f"({total_5d} EVENTOS • CORTE HOY {fecha_hoy} • CONVERSIÓN A GANADORA, FALSO ROJO Y PASE A PRE-GATILLO)"
            )
            ws5d["A2"].value = (
                f"Responde qué pasó cada día con cada moneda Roja: si se convirtió en ganadora, si fue falso rojo, "
                f"y si hoy está comprimida / lista para Pre-Gatillo 5m. (Actualizado: {ts_art} | Último corte Cazador: {fecha_corte_5b})"
            )
            metrics["seguimiento_rojas_5d"] = total_5d

    # 4) 7_AUTOPSIA_1_CORTE_345
    if "7_AUTOPSIA_1_CORTE_345" in wb.sheetnames:
        ws7 = wb["7_AUTOPSIA_1_CORTE_345"]
        for r in range(6, ws7.max_row + 1):
            raw_m = str(ws7.cell(r, 1).value or "").strip().upper()
            if not raw_m or raw_m.startswith("BLOQUE"):
                break
            mon = normalize_coin(raw_m)
            if mon and mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                p_act = tickers_24h[mon]["lastPrice"]
                p_v = safe_float(ws7.cell(r, 5).value, 0.0)
                ws7.cell(r, 6, p_act)
                if p_v > 0:
                    ws7.cell(r, 7, round((p_act - p_v) / p_v, 4))
                ws7.cell(r, 8, round(tickers_24h[mon]["priceChangePercent"] / 100.0, 4))
                metrics["autopsia1_act"] += 1

    # 5) 0_DASHBOARD_EJECUTIVO
    if "0_DASHBOARD_EJECUTIVO" in wb.sheetnames:
        ws0 = wb["0_DASHBOARD_EJECUTIVO"]
        js_cnt = len(json_ctx.get("archivos_json", []))
        btc_tag = ""
        if btc_vivo and btc_vivo.get("btc_precio_vivo"):
            btc_tag = f" • BTC: ${float(btc_vivo['btc_precio_vivo']):,.0f} ({btc_vivo.get('btc_status')})"
        ws0["A2"] = (
            f"Motor {BOT_NAME} • Vivo: {ts_art}{btc_tag} "
            f"• Libro: {DEFAULT_EXCEL_FILE} • JSONs: {js_cnt} • Espejo Cazador: {len(caz_coins)} • Tesoros Rojos: {len(roja_coins)}"
        )
        if rojas_activas_count > 0:
            ws0["C10"] = f"Pestaña 5_ROJAS_Y_COMPRIMIDAS (históricas + {rojas_activas_count} activas Cazador)"
        ws0["A18"] = f"3. TOP 10 OPERATIVO EN VIVO (CORTE {ts_short})"
        for r in range(20, 30):
            mon = normalize_coin(ws0.cell(r, 2).value)
            if not mon:
                continue
            if mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                p_act = tickers_24h[mon]["lastPrice"]
                sl_v, tp1_v, _ = calcular_niveles_spot(p_act)
                ws0.cell(r, 9, p_act)
                ws0.cell(r, 10, sl_v)
                ws0.cell(r, 11, tp1_v)
                ws0.cell(r, 12, round(tickers_24h[mon]["priceChangePercent"] / 100.0, 4))
                metrics["top10_act"] += 1
            if mon in tech_map:
                rsi_1h = tech_map[mon].get("timeframes", {}).get("1h", {}).get("rsi14")
                ob_r = tech_map[mon].get("libro_ordenes", {}).get("imbalance_bid_ask")
                if rsi_1h is not None:
                    ws0.cell(r, 13, round(rsi_1h, 1))
                if ob_r is not None:
                    ws0.cell(r, 14, ob_r)

    return metrics


def _leer_extremos_previos_15(wb: openpyxl.Workbook) -> Dict[Tuple[str, str], Tuple[Optional[float], Optional[float]]]:
    """Lee % Máx. y % Mín. históricos guardados en 15_COMPRIMIDAS_SEG_CONTINUO para no perder extremos."""
    extremos: Dict[Tuple[str, str], Tuple[Optional[float], Optional[float]]] = {}
    sheet_name = "15_COMPRIMIDAS_SEG_CONTINUO"
    if sheet_name not in wb.sheetnames:
        return extremos
    ws = wb[sheet_name]
    current_date = ""
    date_re = re.compile(r"\[(\d{4}-\d{2}-\d{2})\]")
    for r in range(1, ws.max_row + 1):
        c1 = str(ws.cell(r, 1).value or "").strip()
        m_dt = date_re.search(c1)
        if m_dt:
            current_date = m_dt.group(1)
            continue
        if not current_date:
            continue
        if c1.isdigit():
            mon = normalize_coin(ws.cell(r, 2).value)
            if not mon:
                continue
            raw_max = ws.cell(r, 8).value
            raw_min = ws.cell(r, 9).value
            f_max = safe_float(raw_max, None)
            f_min = safe_float(raw_min, None)
            p_max: Optional[float] = (f_max * 100.0 if isinstance(raw_max, (int, float)) else f_max) if f_max is not None else None
            p_min: Optional[float] = (f_min * 100.0 if isinstance(raw_min, (int, float)) else f_min) if f_min is not None else None
            extremos[(current_date, mon)] = (p_max, p_min)
    return extremos


def _respaldar_comentarios_15(ws: openpyxl.worksheet.worksheet.Worksheet) -> Tuple[Dict[Tuple[str, str, int], Comment], Dict[Tuple[int, int], Comment]]:
    """Respalda comentarios existentes por (fecha, moneda, col) y respaldo por coordenada (fila, col)."""
    by_key: Dict[Tuple[str, str, int], Comment] = {}
    by_coord: Dict[Tuple[int, int], Comment] = {}
    current_date = ""
    date_re = re.compile(r"\[(\d{4}-\d{2}-\d{2})\]")
    for r in range(1, ws.max_row + 1):
        c1 = str(ws.cell(r, 1).value or "").strip()
        m_dt = date_re.search(c1)
        if m_dt:
            current_date = m_dt.group(1)
        mon = normalize_coin(ws.cell(r, 2).value) if (current_date and c1.isdigit()) else ""
        for c in range(1, ws.max_column + 1):
            cmt = ws.cell(r, c).comment
            if cmt is not None:
                cmt_copy = copy(cmt)
                if current_date and mon:
                    by_key[(current_date, mon, c)] = cmt_copy
                else:
                    by_coord[(r, c)] = cmt_copy
    return by_key, by_coord


def actualizar_seguimiento_continuo_15(
    wb: openpyxl.Workbook,
    caz_coins: set,
    df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
) -> int:
    """
    Crea o actualiza in-place la pestaña 15_COMPRIMIDAS_SEG_CONTINUO desde octubre 2026 hasta hoy:
- Reutiliza el objeto worksheet existente para no romper referencias/fórmulas externas (#REF!).
- Preserva comentarios de usuario reaplicándolos por (fecha, moneda, col) o coordenada.
- Bloque FIJO (A:E): N° | NOMBRE | Base 0% | % Subida | Result. (TOP 10 / GANADORA / NO unificado)
- Bloque VIVO (F:L): Actual ($) | % Hoy | % Máx. | % Mín. | BB 1H % | Días | Estado Vivo
    """
    sheet_name = "15_COMPRIMIDAS_SEG_CONTINUO"
    if df_reg is None or df_reg.empty or "Cat_Norm" not in df_reg.columns:
        return 0

    extremos_prev = _leer_extremos_previos_15(wb)

    df = df_reg[df_reg["Cat_Norm"] == "ROJA"].copy()
    if caz_coins:
        df = df[df["Moneda_Norm"].isin(caz_coins)]
    if df.empty:
        return 0

    df["Fecha_dt"] = pd.to_datetime(df["Fecha_dt"], errors="coerce")
    df = df[df["Fecha_dt"].notna()].copy()
    if df.empty:
        return 0

    df = df[df["Fecha_dt"] >= pd.Timestamp("2026-10-01")].copy()
    if df.empty:
        return 0

    df["Fecha_S"] = df["Fecha_dt"].dt.strftime("%Y-%m-%d")
    df["Precio_Ini"] = pd.to_numeric(df["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df.columns else 0.0
    df["Max_Sub_Pct"] = df["Máx. Subida (%)"].apply(normalizar_max_subida_pct) if "Máx. Subida (%)" in df.columns else 0.0
    res_col = next((c for c in df.columns if "result" in str(c).lower() or "top" in str(c).lower() or "clasif" in str(c).lower()), None)

    df = df.sort_values(["Fecha_S", "Max_Sub_Pct", "Moneda_Norm"], ascending=[False, False, True])
    df_day = df.drop_duplicates(subset=["Fecha_S", "Moneda_Norm"], keep="first").copy()

    hoy_dt = ahora_art().date()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")

    cmts_by_key: Dict[Tuple[str, str, int], Comment] = {}
    cmts_by_coord: Dict[Tuple[int, int], Comment] = {}
    num_cols = 12

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        cmts_by_key, cmts_by_coord = _respaldar_comentarios_15(ws)
        prev_max_r = ws.max_row
        prev_max_c = max(num_cols, ws.max_column)
        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
        empty_fill = PatternFill(fill_type=None)
        empty_border = Border()
        default_font = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
        default_align = Alignment(horizontal="general", vertical="center")
        for r_clr in range(1, prev_max_r + 1):
            for c_clr in range(1, prev_max_c + 1):
                cell_clr = ws.cell(r_clr, c_clr)
                cell_clr.value = None
                cell_clr.fill = empty_fill
                cell_clr.border = empty_border
                cell_clr.font = default_font
                cell_clr.alignment = default_align
                cell_clr.number_format = "General"
                cell_clr.comment = None
    else:
        ws = wb.create_sheet(title=sheet_name)

    ws.sheet_properties.tabColor = "FF7F1D1D"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(border_style="thin", color="FFCBD5E1")
    med_dark = Side(border_style="medium", color="FF0F172A")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_sep = Border(left=med_dark, right=thin, top=thin, bottom=thin)
    border_hdr = Border(left=thin, right=thin, top=thin, bottom=med_dark)
    border_hdr_sep = Border(left=med_dark, right=thin, top=thin, bottom=med_dark)

    fill_title = PatternFill("solid", fgColor="FF7F1D1D")
    fill_sub = PatternFill("solid", fgColor="FFF1F5F9")
    fill_week = PatternFill("solid", fgColor="FFE2E8F0")
    fill_day = PatternFill("solid", fgColor="FFDBEAFE")
    fill_hdr_fijo = PatternFill("solid", fgColor="FF1E293B")
    fill_hdr_vivo = PatternFill("solid", fgColor="FF0F766E")
    fill_top10 = PatternFill("solid", fgColor="FFDCFCE7")
    fill_win = PatternFill("solid", fgColor="FFFEF3C7")
    fill_sl = PatternFill("solid", fgColor="FFFEE2E2")
    fill_caja = PatternFill("solid", fgColor="FFE0F2FE")
    fill_zebra = PatternFill("solid", fgColor="FFF8FAFC")
    fill_white = PatternFill("solid", fgColor="FFFFFFFF")

    font_title = Font(name="Calibri", size=12, bold=True, color="FFFFFFFF")
    font_sub = Font(name="Calibri", size=9, italic=True, color="FF334155")
    font_week = Font(name="Calibri", size=10, bold=True, color="FF0F172A")
    font_day = Font(name="Calibri", size=10, bold=True, color="FF1E3A8A")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    font_body = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
    font_bold = Font(name="Calibri", size=10, bold=True, color="FF0F172A")
    font_pos = Font(name="Calibri", size=10, bold=True, color="FF15803D")
    font_neg = Font(name="Calibri", size=10, bold=True, color="FFB91C1C")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    c1 = ws.cell(1, 1, "SEGUIMIENTO CONTINUO DE MONEDAS COMPRIMIDAS / ROJAS POR DÍA • OCT–DIC 2026 (A:E FIJO | F:L VIVO)")
    c1.font = font_title
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26
    for col in range(1, num_cols + 1):
        ws.cell(1, col).fill = fill_title

    total_unicas = len(df_day)
    total_dias = df_day["Fecha_S"].nunique()
    f_min = df_day["Fecha_S"].min()
    f_max = df_day["Fecha_S"].max()
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
    c2 = ws.cell(
        2, 1,
        f"Únicas (Fecha+Moneda): {total_unicas} | Días: {total_dias} ({f_min} a {f_max}) | "
        f"Actualizado: {ts_art} | Bloque Fijo (A:E) nunca se reordena; Bloque Vivo (F:L) se actualiza en cada ciclo."
    )
    c2.font = font_sub
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18
    for col in range(1, num_cols + 1):
        ws.cell(2, col).fill = fill_sub

    df_day["ISO_Year"] = df_day["Fecha_dt"].dt.isocalendar().year.astype(int)
    df_day["ISO_Week"] = df_day["Fecha_dt"].dt.isocalendar().week.astype(int)
    df_day["Week_Key"] = df_day["ISO_Year"].astype(str) + "-W" + df_day["ISO_Week"].astype(str).str.zfill(2)

    headers = [
        "N°", "NOMBRE", "Base 0%", "% Subida", "Result.",
        "Actual ($)", "% Hoy", "% Máx.", "% Mín.", "BB 1H %", "Días", "Estado Vivo",
    ]
    row_cur = 4
    total_rows_written = 0

    for week_key in sorted(df_day["Week_Key"].unique(), reverse=True):
        df_w = df_day[df_day["Week_Key"] == week_key]
        ws.merge_cells(start_row=row_cur, start_column=1, end_row=row_cur, end_column=num_cols)
        cw = ws.cell(row_cur, 1, f"SEMANA {week_key}  ({len(df_w)} monedas | {df_w['Fecha_S'].nunique()} días)")
        cw.font = font_week
        cw.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[row_cur].height = 20
        for col in range(1, num_cols + 1):
            ws.cell(row_cur, col).fill = fill_week
        row_cur += 1

        for fecha_s in sorted(df_w["Fecha_S"].unique(), reverse=True):
            df_d = df_w[df_w["Fecha_S"] == fecha_s].sort_values(["Max_Sub_Pct", "Moneda_Norm"], ascending=[False, True])
            dt_obj = datetime.strptime(fecha_s, "%Y-%m-%d")
            dias_trans = max(1, (hoy_dt - dt_obj.date()).days + 1)

            g8_cnt = int((df_d["Max_Sub_Pct"] >= 8.0).sum())
            t10_cnt = 0
            gan_cnt = 0
            if res_col and res_col in df_d.columns:
                rc_s = df_d[res_col].astype(str).str.upper()
                t10_cnt = int(rc_s.str.contains("TOP 10|TOP10", regex=True).sum())
                gan_cnt = int(rc_s.str.contains("GANADORA", regex=False).sum())

            ws.merge_cells(start_row=row_cur, start_column=1, end_row=row_cur, end_column=num_cols)
            cd = ws.cell(row_cur, 1, f"{_fmt_dia_es(dt_obj)}  ({len(df_d)} | T10:{t10_cnt} | G:{gan_cnt} | >=8%:{g8_cnt})  [{fecha_s}]")
            cd.font = font_day
            cd.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            ws.row_dimensions[row_cur].height = 19
            for col in range(1, num_cols + 1):
                ws.cell(row_cur, col).fill = fill_day
            row_cur += 1

            ws.row_dimensions[row_cur].height = 22
            for col_i, h_txt in enumerate(headers, start=1):
                hc = ws.cell(row_cur, col_i, h_txt)
                hc.font = font_hdr
                hc.fill = fill_hdr_fijo if col_i <= 5 else fill_hdr_vivo
                hc.border = border_hdr_sep if col_i == 6 else border_hdr
                hc.alignment = Alignment(horizontal="center", vertical="center")
            row_cur += 1

            for idx_pos, (_, rr) in enumerate(df_d.iterrows(), start=1):
                mon = normalize_coin(rr["Moneda_Norm"])
                if not mon:
                    continue
                base_p = float(rr["Precio_Ini"])
                sub_hist_pct = round(float(rr["Max_Sub_Pct"]), 1)

                raw_res = str(rr[res_col]).strip().upper() if (res_col and pd.notna(rr.get(res_col))) else ""
                if "TOP 10" in raw_res or "TOP10" in raw_res:
                    res_lbl = "TOP 10"
                elif "GANADORA" in raw_res or sub_hist_pct >= 8.0:
                    res_lbl = "GANADORA"
                else:
                    res_lbl = "NO"

                tk = tickers_24h.get(mon, {})
                p_vivo = safe_float(tk.get("lastPrice"), 0.0)
                p_high_24 = safe_float(tk.get("highPrice"), p_vivo)
                p_low_24 = safe_float(tk.get("lowPrice"), p_vivo)

                pct_hoy: Optional[float] = None
                pct_hi_24: Optional[float] = None
                pct_lo_24: Optional[float] = None
                if base_p > 0 and p_vivo > 0:
                    pct_hoy = ((p_vivo - base_p) / base_p) * 100.0
                    pct_hi_24 = ((max(p_high_24, p_vivo) - base_p) / base_p) * 100.0
                    pct_lo_24 = ((min(p_low_24, p_vivo) - base_p) / base_p) * 100.0

                prev_max, prev_min = extremos_prev.get((fecha_s, mon), (None, None))
                cand_max = [sub_hist_pct]
                if prev_max is not None:
                    cand_max.append(prev_max)
                if pct_hoy is not None:
                    cand_max.append(pct_hoy)
                if pct_hi_24 is not None and dias_trans <= 2:
                    cand_max.append(pct_hi_24)
                pct_max_vivo = round(max(cand_max), 1)

                cand_min: List[float] = []
                if prev_min is not None:
                    cand_min.append(prev_min)
                if pct_hoy is not None:
                    cand_min.append(pct_hoy)
                if pct_lo_24 is not None and dias_trans <= 2:
                    cand_min.append(pct_lo_24)
                pct_min_vivo: Optional[float] = round(min(cand_min), 1) if cand_min else None

                tm = tech_map.get(mon, {})
                bb_1h_v = tm.get("bb_1h") if tm.get("dato_5m_valido") else None

                if pct_max_vivo >= 15.5:
                    estado_vivo = "TP1 HIT (+15.5%)"
                    bg_vivo = fill_top10
                elif pct_max_vivo >= 8.0:
                    estado_vivo = "GANADORA (>=+8%)"
                    bg_vivo = fill_win
                elif pct_hoy is not None and pct_hoy <= -3.5:
                    estado_vivo = "SL TOCADO (-3.5%)"
                    bg_vivo = fill_sl
                elif bb_1h_v is not None and 0 < safe_float(bb_1h_v, 99.0) <= 6.5:
                    estado_vivo = "EN CAJA (RELEVO)"
                    bg_vivo = fill_caja
                elif p_vivo > 0:
                    estado_vivo = "EN SEGUIMIENTO"
                    bg_vivo = fill_white if idx_pos % 2 == 1 else fill_zebra
                else:
                    estado_vivo = "SIN DATO VIVO"
                    bg_vivo = fill_white if idx_pos % 2 == 1 else fill_zebra

                bg_fijo = (
                    fill_top10 if res_lbl in ("TOP 10", "GANADORA")
                    else (fill_white if idx_pos % 2 == 1 else fill_zebra)
                )

                row_vals = [
                    idx_pos,
                    mon,
                    base_p,
                    round(sub_hist_pct / 100.0, 4),
                    res_lbl,
                    p_vivo if p_vivo > 0 else "-",
                    round(pct_hoy / 100.0, 4) if pct_hoy is not None else "-",
                    round(pct_max_vivo / 100.0, 4),
                    round(pct_min_vivo / 100.0, 4) if pct_min_vivo is not None else "-",
                    round(safe_float(bb_1h_v, 0.0), 1) if bb_1h_v is not None else "-",
                    dias_trans,
                    estado_vivo,
                ]

                ws.row_dimensions[row_cur].height = 18
                for col_i, val in enumerate(row_vals, start=1):
                    cell = ws.cell(row_cur, col_i, val)
                    cell.border = border_sep if col_i == 6 else border_cell
                    cell.fill = bg_fijo if col_i <= 5 else bg_vivo
                    cell.font = font_bold if col_i == 2 else font_body

                    if col_i in (1, 5, 11, 12):
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif col_i == 2:
                        cell.alignment = Alignment(horizontal="left", vertical="center")
                    else:
                        cell.alignment = Alignment(horizontal="right", vertical="center")

                    if col_i in (3, 6) and isinstance(val, (int, float)):
                        cell.number_format = "0.000000" if val < 1.0 else "0.0000"
                    elif col_i in (4, 7, 8, 9) and isinstance(val, (int, float)):
                        cell.number_format = "0.0%"
                        if col_i == 7:
                            cell.font = font_pos if val > 0 else (font_neg if val < 0 else font_body)
                    elif col_i == 10 and isinstance(val, (int, float)):
                        cell.number_format = '0.0"%"'

                    restored_cmt = cmts_by_key.get((fecha_s, mon, col_i))
                    if restored_cmt is not None:
                        cell.comment = restored_cmt

                row_cur += 1
                total_rows_written += 1

            ws.row_dimensions[row_cur].height = 8
            row_cur += 1

    for (r_c, c_c), cmt_obj in cmts_by_coord.items():
        if ws.cell(r_c, c_c).comment is None:
            ws.cell(r_c, c_c).comment = cmt_obj

    col_widths = {
        1: 5, 2: 14, 3: 12, 4: 10, 5: 10,
        6: 12, 7: 9, 8: 9, 9: 9, 10: 9, 11: 6, 12: 20,
    }
    for col_i, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_i)].width = width
    ws.freeze_panes = "A3"

    logger.info("Pestaña %s actualizada in-place: %d filas en %d días (%s a %s).", sheet_name, total_rows_written, total_dias, f_min, f_max)
    return total_rows_written


def sincronizar_y_ordenar_todo_v54(
    wb: openpyxl.Workbook,
    caz_coins: set,
    caz_stats: Dict[str, Dict[str, Any]],
    df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
) -> Dict[str, int]:
    """
    Sincroniza y ordena de una sola vez:
- 6_PREGATILLO_5M_CARRIL2 (exactamente las mismas monedas que 5B_COMPRIMIDAS_TRADER) + ref de fila en 5B
- 5C_VERDE_A_ROJA (hasta hoy + ordenada por Fecha_Referencia desc)
- 5E_TESOROS_CICLO_COMPLETO (todas las Rojas de Cazador + ordenada por 1ra_Fecha_Roja desc)
- 7_AUTOPSIA_1_CORTE_345 (Bloque A ordenado por Fecha Verde desc)
- 8_AUTOPSIA_2_GANADORAS_HOY (Bloque A con ganadoras reales del último corte)
- 9_AUTOPSIA_3_FORENSE_24H (Bloque A con eventos >= +8% del último corte)
- 10_CAZADOR_Y_EMBUDO (reconstruye faltantes desde 3_REGISTRO_MAESTRO + col D prob_ia 0-100 + ordena desc)
- 15_COMPRIMIDAS_SEG_CONTINUO (seguimiento continuo diario in-place con bloque fijo A:E + bloque vivo F:L)
    """
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    ts_short = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    fecha_hoy = ahora_art().strftime("%Y-%m-%d")
    out = {
        "pregatillo_sync_5b": 0,
        "c5_total": 0,
        "e5_total": 0,
        "autopsia1_ordenadas": 0,
        "autopsia2_hoy": 0,
        "autopsia3_hoy": 0,
        "embudo10_total": 0,
        "seg_continuo_15": 0,
    }

    if df_reg is None or df_reg.empty:
        return out

    df = df_reg.copy()
    if "Moneda_Norm" not in df.columns:
        df["Moneda_Norm"] = df["Moneda"].apply(normalize_coin)
    df = df[df["Moneda_Norm"] != ""]
    if caz_coins:
        df = df[df["Moneda_Norm"].isin(caz_coins)]
    if df.empty:
        return out

    df["Cat_Norm"] = df["Cat_Norm"].astype(str).str.strip().str.upper()
    df["Fecha_dt"] = pd.to_datetime(df["Fecha_dt"], errors="coerce")
    df["Fecha_S"] = df["Fecha_dt"].dt.strftime("%Y-%m-%d").fillna(fecha_hoy)
    df["Precio_Ini"] = pd.to_numeric(df["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df.columns else 0.0
    df["Max_Sub_Pct"] = df["Máx. Subida (%)"].apply(normalizar_max_subida_pct) if "Máx. Subida (%)" in df.columns else 0.0

    prob_col = next((c for c in df.columns if "prob" in str(c).lower() and "ia" in str(c).lower()), None)

    df_valid_dt = df[df["Fecha_dt"].notna()]
    corte_dt = df_valid_dt["Fecha_dt"].max() if not df_valid_dt.empty else None
    fecha_corte = corte_dt.strftime("%Y-%m-%d") if corte_dt is not None else fecha_hoy

    # 1) 6_PREGATILLO_5M_CARRIL2
    coins_5b: List[str] = []
    if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
        ws5b = wb["5B_COMPRIMIDAS_TRADER"]
        for r in range(5, ws5b.max_row + 1):
            raw_m = str(ws5b.cell(r, 2).value or "").strip().upper()
            if not raw_m or raw_m.startswith("2.") or raw_m == "MONEDA":
                break
            mc = normalize_coin(raw_m)
            if mc and mc not in coins_5b:
                coins_5b.append(mc)

    if "6_PREGATILLO_5M_CARRIL2" in wb.sheetnames and coins_5b:
        ws6 = wb["6_PREGATILLO_5M_CARRIL2"]
        end_b1 = 5
        for r in range(6, ws6.max_row + 1):
            c1 = str(ws6.cell(r, 1).value or "").strip().upper()
            if not c1 or c1.startswith("2.") or c1 == "RANK":
                break
            end_b1 = r
        old_b1_cnt = max(0, end_b1 - 5)

        if len(coins_5b) > old_b1_cnt:
            ws6.insert_rows(6 + old_b1_cnt, amount=len(coins_5b) - old_b1_cnt)
        elif old_b1_cnt > len(coins_5b):
            ws6.delete_rows(6 + len(coins_5b), old_b1_cnt - len(coins_5b))

        coin_to_row_6: Dict[str, int] = {}
        for i, mon in enumerate(coins_5b):
            rr = 6 + i
            coin_to_row_6[mon] = rr
            t_info = tech_map.get(mon, {})
            p_act = tickers_24h[mon]["lastPrice"] if (mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0) else safe_float(t_info.get("precio"), 0.0)
            ob_r = t_info.get("libro_ordenes", {}).get("imbalance_bid_ask")
            bb_w = t_info.get("bb_1h")
            al_5m = t_info.get("alineacion_5m", "N/D")
            vol_5m = t_info.get("vol_5m_mult")
            tk_b = t_info.get("taker_buy_5m_real_pct")
            if tk_b is None:
                tk_b = t_info.get("taker_buy_pct")
            tf5 = t_info.get("timeframes", {}).get("5m", {})
            tf15 = t_info.get("timeframes", {}).get("15m", {})
            macd_h = (tf5.get("macd") or {}).get("histogram")
            rsi_5m = tf5.get("rsi14")
            sl_v, tp1_v, _ = calcular_niveles_spot(p_act) if p_act > 0 else (0.0, 0.0, 0.0)

            ws6.cell(rr, 1, mon)
            ws6.cell(rr, 2, p_act)
            ws6.cell(rr, 3, "6/6" if t_info.get("dato_5m_valido") else "5/6")
            ws6.cell(rr, 4, ob_r if ob_r is not None else "-")
            ws6.cell(rr, 5, bb_w if bb_w is not None else "-")
            ws6.cell(rr, 6, al_5m)
            ws6.cell(rr, 7, "ALINEADA" if (tf15.get("ma7") and tf15.get("ma25") and tf15["ma7"] >= tf15["ma25"]) else "NUDO COMPRIMIDO")
            ws6.cell(rr, 8, "HISTOGRAMA +" if (macd_h is not None and macd_h > 0) else "NEUTRO / BAJISTA")
            ws6.cell(rr, 9, vol_5m if vol_5m is not None else "-")
            ws6.cell(rr, 10, tk_b if tk_b is not None else "-")
            ws6.cell(rr, 11, round(rsi_5m, 1) if rsi_5m is not None else "-")
            if ws6.max_column >= 14:
                ws6.cell(rr, 13, sl_v)
                ws6.cell(rr, 14, tp1_v)

        ws6.cell(4, 1, f"1. ROJAS COMPRIMIDAS ACTIVAS EN PRE-GATILLO 5M (CORTE VIVO {ts_short} • {len(coins_5b)} MONEDAS • SYNC 5B)")
        out["pregatillo_sync_5b"] = len(coins_5b)

        if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
            ws5b = wb["5B_COMPRIMIDAS_TRADER"]
            for r in range(5, ws5b.max_row + 1):
                raw_m = str(ws5b.cell(r, 2).value or "").strip().upper()
                if not raw_m or raw_m.startswith("2.") or raw_m == "MONEDA":
                    break
                mc = normalize_coin(raw_m)
                if mc in coin_to_row_6:
                    ws5b.cell(r, 21, f"6_PREGATILLO_5M_CARRIL2 (Fila {coin_to_row_6[mc]})")

    if "0_DASHBOARD_EJECUTIVO" in wb.sheetnames and coins_5b:
        ws0 = wb["0_DASHBOARD_EJECUTIVO"]
        last_r6 = 6 + len(coins_5b) - 1
        ws0["B11"] = f"=COUNTA('6_PREGATILLO_5M_CARRIL2'!A6:A{last_r6})"
        ws0["C11"] = f"Pestaña 6_PREGATILLO_5M_CARRIL2 ({len(coins_5b)} sincronizadas con 5B)"

    # 2) 5C_VERDE_A_ROJA
    if "5C_VERDE_A_ROJA" in wb.sheetnames:
        ws5c = wb["5C_VERDE_A_ROJA"]
        rows_5c: List[List[Any]] = []
        seen_5c: Set[Tuple[str, str]] = set()
        max_c5c = max(12, ws5c.max_column)

        for r in range(5, ws5c.max_row + 1):
            mon = normalize_coin(ws5c.cell(r, 2).value)
            if not mon:
                continue
            f_ref = str(ws5c.cell(r, 3).value or "")[:10]
            seen_5c.add((mon, f_ref))
            vals = [ws5c.cell(r, c).value for c in range(1, max_c5c + 1)]
            vals[1] = mon

            f_1ra = str(vals[9] or "")[:10]
            if re.match(r"^\d{4}-\d{2}-\d{2}$", f_1ra):
                try:
                    vals[10] = max(0, (datetime.strptime(fecha_hoy, "%Y-%m-%d") - datetime.strptime(f_1ra, "%Y-%m-%d")).days)
                except Exception:
                    pass
            if mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                sub_r = df[(df["Moneda_Norm"] == mon) & (df["Cat_Norm"] == "ROJA")].sort_values("Fecha_dt")
                if not sub_r.empty and sub_r["Precio_Ini"].iloc[-1] > 0:
                    vals[6] = round(((tickers_24h[mon]["lastPrice"] - sub_r["Precio_Ini"].iloc[-1]) / sub_r["Precio_Ini"].iloc[-1]) * 100.0, 2)
            rows_5c.append(vals)

        for mon, st in caz_stats.items():
            if not mon or (caz_coins and mon not in caz_coins):
                continue
            if not (int(st.get("veces_verde", 0)) > 0 and int(st.get("veces_roja", 0)) > 0):
                continue
            sub_m = df[df["Moneda_Norm"] == mon].sort_values("Fecha_dt")
            sub_r = sub_m[sub_m["Cat_Norm"] == "ROJA"]
            if sub_m.empty or sub_r.empty:
                continue
            f_ref = str(sub_r["Fecha_S"].iloc[-1])[:10]
            if (mon, f_ref) in seen_5c:
                continue
            f_1ra = str(sub_m["Fecha_S"].iloc[0])[:10]
            try:
                dias = max(0, (datetime.strptime(fecha_hoy, "%Y-%m-%d") - datetime.strptime(f_1ra, "%Y-%m-%d")).days)
            except Exception:
                dias = 0
            a_cnt = int(st.get("veces_amarilla", 0))
            ret_max = round(float(sub_m["Max_Sub_Pct"].max()), 2)
            p_ini = float(sub_r["Precio_Ini"].iloc[-1])
            p_act = tickers_24h[mon]["lastPrice"] if (mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0) else p_ini
            ret_act = round(((p_act - p_ini) / p_ini) * 100.0, 2) if (p_ini > 0 and p_act > 0) else 0.0
            new_row = [None] * max_c5c
            new_row[1] = mon
            new_row[2] = f_ref
            new_row[3] = "VERDE -> ROJA DIRECTA (sin Amarilla)" if a_cnt == 0 else "VERDE -> AMARILLA -> ROJA (con rotación)"
            new_row[4] = "NO" if a_cnt == 0 else "SI"
            new_row[5] = ret_max
            new_row[6] = ret_act
            new_row[7] = "SI" if ret_max >= 8.0 else "NO"
            new_row[8] = "SI" if ret_max >= 15.5 else "NO"
            new_row[9] = f_1ra
            new_row[10] = dias
            new_row[11] = f"PreGatillo 5m ({fecha_hoy})" if mon in coins_5b else f"Cazador V6 ({fecha_corte})"
            rows_5c.append(new_row)
            seen_5c.add((mon, f_ref))

        rows_5c.sort(key=lambda x: (str(x[2] or ""), safe_float(x[5], 0.0)), reverse=True)
        old_5c = max(0, ws5c.max_row - 4)
        for idx, vals in enumerate(rows_5c):
            vals[0] = idx + 1
            for c, v in enumerate(vals, start=1):
                ws5c.cell(5 + idx, c, v)
        if old_5c > len(rows_5c):
            ws5c.delete_rows(5 + len(rows_5c), old_5c - len(rows_5c))
        ws5c["A1"] = f"TRANSICIÓN VERDE -> ROJA (DIRECTA Y CON ROTACIÓN • {len(rows_5c)} REGISTROS • CORTE {fecha_corte})"
        ws5c["A2"] = f"Ordenada por fecha descendente. Actualizado: {ts_art}"
        out["c5_total"] = len(rows_5c)

    # 3) 5E_TESOROS_CICLO_COMPLETO
    if "5E_TESOROS_CICLO_COMPLETO" in wb.sheetnames:
        ws5e = wb["5E_TESOROS_CICLO_COMPLETO"]
        prev_5e: Dict[str, List[Any]] = {}
        max_c5e = max(10, ws5e.max_column)
        for r in range(5, ws5e.max_row + 1):
            mon = normalize_coin(ws5e.cell(r, 1).value)
            if mon:
                prev_5e[mon] = [ws5e.cell(r, c).value for c in range(1, max_c5e + 1)]

        df_rojas = df[df["Cat_Norm"] == "ROJA"]
        rows_5e: List[List[Any]] = []
        for mon, grp in df_rojas.groupby("Moneda_Norm"):
            sub = grp.sort_values("Fecha_dt")
            f_1ra_r = str(sub["Fecha_S"].iloc[0])[:10]
            veces_r = int(len(sub))
            max_sub = round(float(sub["Max_Sub_Pct"].max()), 2)
            wins = sub[sub["Max_Sub_Pct"] >= 8.0]
            f_1ra_win = str(wins["Fecha_S"].iloc[0])[:10] if not wins.empty else "PENDIENTE / SIN WIN >=+8%"
            dias_win: Any = "-"
            if not wins.empty:
                try:
                    dias_win = max(0, (datetime.strptime(f_1ra_win, "%Y-%m-%d") - datetime.strptime(f_1ra_r, "%Y-%m-%d")).days)
                except Exception:
                    dias_win = "-"

            base = list(prev_5e.get(mon, [None] * max_c5e))
            if len(base) < max_c5e:
                base.extend([None] * (max_c5e - len(base)))
            base[0] = mon
            base[1] = f_1ra_r
            base[2] = veces_r
            base[3] = f_1ra_win
            base[4] = dias_win
            base[5] = max(safe_float(base[5], 0.0), max_sub)
            base[9] = f"FASE INVESTIGACIÓN POST-WIN ({fecha_corte})" if not wins.empty else f"SEGUIMIENTO DIARIO ACTIVO ({fecha_corte})"
            rows_5e.append(base)

        rows_5e.sort(key=lambda x: (str(x[1] or ""), safe_float(x[2], 0.0)), reverse=True)
        old_5e = max(0, ws5e.max_row - 4)
        for idx, vals in enumerate(rows_5e):
            for c, v in enumerate(vals, start=1):
                ws5e.cell(5 + idx, c, v)
        if old_5e > len(rows_5e):
            ws5e.delete_rows(5 + len(rows_5e), old_5e - len(rows_5e))
        ws5e["A1"] = f"TESOROS ROJOS • SEGUIMIENTO CONTINUO HASTA GANADORA Y POST-WIN ({len(rows_5e)} MONEDAS • CORTE {fecha_corte})"
        out["e5_total"] = len(rows_5e)

    # 4) 7_AUTOPSIA_1_CORTE_345
    if "7_AUTOPSIA_1_CORTE_345" in wb.sheetnames:
        ws7 = wb["7_AUTOPSIA_1_CORTE_345"]
        end_7a = 5
        for r in range(6, ws7.max_row + 1):
            c1 = str(ws7.cell(r, 1).value or "").strip().upper()
            if not c1 or c1.startswith("BLOQUE"):
                break
            end_7a = r
        if end_7a >= 6:
            max_c7 = ws7.max_column
            rows_7a: List[List[Any]] = []
            for r in range(6, end_7a + 1):
                rows_7a.append([ws7.cell(r, c).value for c in range(1, max_c7 + 1)])
            rows_7a.sort(key=lambda x: str(x[2] or "")[:10], reverse=True)
            for idx, vals in enumerate(rows_7a):
                for c, v in enumerate(vals, start=1):
                    ws7.cell(6 + idx, c, v)
            ws7["A4"] = f"BLOQUE A: UNIVERSO COMPLETO EN CORTE ({len(rows_7a)} MONEDAS • ORDENADO POR FECHA DESC • CORTE {fecha_corte})"
            out["autopsia1_ordenadas"] = len(rows_7a)

    # 5) 8_AUTOPSIA_2_GANADORAS_HOY
    df_corte = df[df["Fecha_S"] == fecha_corte].copy()
    df_win_corte = df_corte[df_corte["Max_Sub_Pct"] >= 8.0].sort_values("Max_Sub_Pct", ascending=False)
    df_win_corte = df_win_corte.drop_duplicates(subset=["Moneda_Norm"], keep="first")

    if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames and not df_win_corte.empty:
        ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
        end_8a = 5
        for r in range(6, ws8.max_row + 1):
            c1 = str(ws8.cell(r, 1).value or "").strip().upper()
            if not c1 or c1.startswith("BLOQUE B"):
                break
            end_8a = r
        old_8a = max(0, end_8a - 5)
        new_8a = len(df_win_corte)
        if new_8a > old_8a:
            ws8.insert_rows(6 + old_8a, amount=new_8a - old_8a)
        elif old_8a > new_8a:
            ws8.delete_rows(6 + new_8a, old_8a - new_8a)

        for idx, (_, rr) in enumerate(df_win_corte.iterrows()):
            r_out = 6 + idx
            mon = rr["Moneda_Norm"]
            p_ini = float(rr["Precio_Ini"])
            p_act = tickers_24h[mon]["lastPrice"] if (mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0) else p_ini
            sub_hoy = round(((p_act - p_ini) / p_ini) * 100.0, 2) if p_ini > 0 else 0.0
            max_sub = round(float(rr["Max_Sub_Pct"]), 2)
            sub_m = df[df["Moneda_Norm"] == mon]
            f_1ra = str(sub_m["Fecha_S"].min())[:10] if not sub_m.empty else fecha_corte

            ws8.cell(r_out, 1, fecha_corte)
            ws8.cell(r_out, 2, mon)
            ws8.cell(r_out, 3, p_ini)
            ws8.cell(r_out, 4, p_act)
            ws8.cell(r_out, 5, sub_hoy)
            ws8.cell(r_out, 6, "CAPTURADA_EN_TOP")
            ws8.cell(r_out, 7, max_sub)
            ws8.cell(r_out, 8, "SÍ")
            ws8.cell(r_out, 9, "CAZADOR_V6 + BINANCE_SPOT")
            ws8.cell(r_out, 10, f_1ra)

        ws8["A1"] = f"AUTOPSIA 2 • GANADORAS DEL DÍA {fecha_corte} ({new_8a} MONEDAS >= +8%)"
        ws8["A4"] = f"BLOQUE A: AUTOPSIA GANADORAS DEL DÍA {fecha_corte} ({new_8a} MONEDAS AUDITADAS)"
        out["autopsia2_hoy"] = new_8a

    # 6) 9_AUTOPSIA_3_FORENSE_24H
    if "9_AUTOPSIA_3_FORENSE_24H" in wb.sheetnames and not df_win_corte.empty:
        ws9 = wb["9_AUTOPSIA_3_FORENSE_24H"]
        end_9a = 5
        for r in range(6, ws9.max_row + 1):
            c1 = str(ws9.cell(r, 1).value or "").strip().upper()
            if not c1 or c1.startswith("BLOQUE B"):
                break
            end_9a = r
        old_9a = max(0, end_9a - 5)
        new_9a = len(df_win_corte)
        if new_9a > old_9a:
            ws9.insert_rows(6 + old_9a, amount=new_9a - old_9a)
        elif old_9a > new_9a:
            ws9.delete_rows(6 + new_9a, old_9a - new_9a)

        for idx, (_, rr) in enumerate(df_win_corte.iterrows()):
            r_out = 6 + idx
            mon = rr["Moneda_Norm"]
            st = caz_stats.get(mon, {})
            ruta = "AMARILLO" if st.get("veces_amarilla", 0) > 0 else "VIA_RAPIDA_VERDE_E1"
            ws9.cell(r_out, 1, fecha_corte)
            ws9.cell(r_out, 2, mon)
            ws9.cell(r_out, 3, "CAPTURADA_EN_TOP")
            ws9.cell(r_out, 4, "ALERTADA_EN_PRE_EXP" if mon in coins_5b else "SEGUIMIENTO_CAZADOR")
            ws9.cell(r_out, 5, ruta)
            ws9.cell(r_out, 6, f"SUBIDA_DIA: +{round(float(rr['Max_Sub_Pct']), 2)}%")

        ws9["A4"] = f"BLOQUE A: AUTOPSIA FORENSE ({new_9a} EVENTOS >= +8% • CORTE {fecha_corte})"
        out["autopsia3_hoy"] = new_9a

    # 7) 10_CAZADOR_Y_EMBUDO (columna D unificada en escala prob_ia 0-100)
    if "10_CAZADOR_Y_EMBUDO" in wb.sheetnames:
        ws10 = wb["10_CAZADOR_Y_EMBUDO"]
        existing_10: Set[Tuple[str, str, str]] = set()
        rows_10: List[List[Any]] = []
        max_c10 = max(10, ws10.max_column)

        for r in range(5, ws10.max_row + 1):
            mon = normalize_coin(ws10.cell(r, 2).value)
            if not mon:
                continue
            f_s = str(ws10.cell(r, 1).value or "")[:10]
            cat_s = str(ws10.cell(r, 3).value or "").strip().upper()
            existing_10.add((f_s, mon, cat_s))
            vals = [ws10.cell(r, c).value for c in range(1, max_c10 + 1)]
            vals[1] = mon
            vals[3] = normalizar_prob_ia_pct(vals[3], 75.0)
            rows_10.append(vals)

        for _, rr in df.iterrows():
            f_s = str(rr["Fecha_S"])[:10]
            mon = rr["Moneda_Norm"]
            cat_s = rr["Cat_Norm"]
            if (f_s, mon, cat_s) in existing_10:
                continue
            sub_pct = round(float(rr["Max_Sub_Pct"]), 2)
            res_aud = "REBOTE_EXITOSO (>=+8%)" if sub_pct >= 8.0 else ("AVANCE_MODERADO (+4% a +8%)" if sub_pct >= 4.0 else "EN_SEGUIMIENTO")
            prob_raw = rr.get(prob_col) if prob_col else None
            nr = [None] * max_c10
            nr[0] = f_s
            nr[1] = mon
            nr[2] = cat_s
            nr[3] = normalizar_prob_ia_pct(prob_raw, 75.0)
            nr[4] = float(rr["Precio_Ini"])
            nr[5] = "1d"
            nr[6] = "ENVIADA_PRE_EXPLOSION" if cat_s == "ROJA" else "NO_APLICA_ETAPA"
            nr[7] = res_aud
            nr[8] = f"Sync directo Cazador V6 ({fecha_corte})"
            nr[9] = 1 if sub_pct >= 8.0 else 0
            rows_10.append(nr)
            existing_10.add((f_s, mon, cat_s))

        rows_10.sort(key=lambda x: (str(x[0] or "")[:10], str(x[1] or "")), reverse=True)
        old_10 = max(0, ws10.max_row - 4)
        for idx, vals in enumerate(rows_10):
            for c, v in enumerate(vals, start=1):
                ws10.cell(5 + idx, c, v)
        if old_10 > len(rows_10):
            ws10.delete_rows(5 + len(rows_10), old_10 - len(rows_10))
        ws10["A1"] = f"PUENTE CAZADOR TÁCTICO (ETAPA 1) -> PRE-EXPLOSIÓN ({len(rows_10)} REGISTROS • HASTA {fecha_corte})"
        out["embudo10_total"] = len(rows_10)

    # 8) 15_COMPRIMIDAS_SEG_CONTINUO
    out["seg_continuo_15"] = actualizar_seguimiento_continuo_15(wb, caz_coins, df_reg, tickers_24h, tech_map)

    logger.info("Sync integral v5.8 -> %s", out)
    return out


def _extraer_cadena_v12_desde_libro(
    wb: openpyxl.Workbook,
    caz_coins: set,
    caz_stats: Dict[str, Dict[str, Any]],
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
    json_ctx: Dict[str, Any],
) -> Dict[str, List[Dict[str, Any]]]:
    por_json = json_ctx.get("por_moneda", {})

    def enrich_coin(
        coin: str,
        precio_base: float = 0.0,
        var24_base: float = 0.0,
        bb_base: Optional[float] = None,
        vol_base: Optional[float] = None,
        taker_base: Optional[float] = None,
        alineacion_base: Optional[str] = None,
        extra_meta: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        c = normalize_coin(coin)
        t = tickers_24h.get(c, {})
        tm = tech_map.get(c, {})
        jm = por_json.get(c, {})
        st_caz = caz_stats.get(c, {})

        precio = safe_float(t.get("lastPrice"), 0.0) or safe_float(tm.get("precio"), 0.0) or precio_base or safe_float(jm.get("precio_inicial"), 0.0)
        var_24h = safe_float(t.get("priceChangePercent"), 0.0) if t else (safe_float(tm.get("cambio_24h_pct"), 0.0) or var24_base or safe_float(jm.get("var_24h"), 0.0))

        tm_ok = bool(tm.get("dato_5m_valido", False))
        jm_ok = bool(jm.get("dato_5m_valido", False))

        bb_1h_val: Optional[float] = None
        vol_5m_val: Optional[float] = None
        taker_val: Optional[float] = None
        taker_real_5m: Optional[float] = None
        al_5m = "N/D"

        if tm_ok:
            bb_1h_val = tm.get("bb_1h")
            vol_5m_val = tm.get("vol_5m_mult")
            taker_val = tm.get("taker_buy_pct")
            taker_real_5m = tm.get("taker_buy_5m_real_pct")
            al_5m = str(tm.get("alineacion_5m") or "N/D").strip()
        elif jm_ok:
            bb_1h_val = jm.get("bb_1h")
            vol_5m_val = jm.get("vol_5m_mult")
            taker_val = jm.get("taker_buy_pct")
            al_5m = str(jm.get("alineacion_5m") or "N/D").strip()
        elif vol_base is not None and vol_base > 0:
            bb_1h_val = bb_base if (bb_base is not None and 0 < bb_base <= MAX_BB_WIDTH_OUTLIER_PCT) else None
            vol_5m_val = vol_base
            taker_val = taker_base
            al_5m = str(alineacion_base or "N/D").strip()

        if bb_1h_val is not None and (bb_1h_val < 0 or bb_1h_val > MAX_BB_WIDTH_OUTLIER_PCT):
            bb_1h_val = None

        es_neutro = es_relleno_neutro_5m(bb_1h_val, vol_5m_val, taker_val)
        has_live_5m = bool(
            (bb_1h_val is not None)
            and (vol_5m_val is not None)
            and (taker_val is not None)
            and (not es_neutro)
        )

        if not has_live_5m:
            bb_1h_val = None
            vol_5m_val = None
            taker_val = None
            taker_real_5m = None
            al_5m = "N/D"
        elif al_5m in ("", "0/4", "N/D"):
            pts = 0
            if var_24h > 0:
                pts += 1
            if (vol_5m_val or 0.0) >= 1.2:
                pts += 1
            if (taker_val or 0.0) >= 55.0:
                pts += 1
            if bb_1h_val is not None and 0 < bb_1h_val <= 12.0:
                pts += 1
            al_5m = f"{max(1, pts)}/4" if (precio > 0 or var_24h != 0) else "N/D"

        al_pts = int(safe_float(al_5m, 0)) if has_live_5m else 0
        cat_ref = str(jm.get("catalogacion") or ("VERDE" if st_caz.get("veces_verde", 0) > 0 and st_caz.get("veces_amarilla", 0) == 0 else "ROJA"))
        es_salto_vr = has_live_5m and (
            bool(tm.get("salto_verde_rojo"))
            or bool(jm.get("salto_verde_rojo"))
            or detectar_salto_verde_a_rojo(
                catalogacion=cat_ref,
                bb_1h=safe_float(bb_1h_val, 0.0),
                vol_mult=safe_float(vol_5m_val, 0.0),
                taker_buy_pct=safe_float(taker_val, 0.0),
                var_24h=var_24h,
                alineacion_pts=al_pts,
                historial_cazador=st_caz,
                texto_senales=str(jm.get("etapa") or ""),
            )
        )

        sl_v, tp1_v, tp2_v = calcular_niveles_spot(precio)
        dash_url = construir_url_dashboard(f"{c}USDT", precio, var_24h)
        item: Dict[str, Any] = {
            "coin": c,
            "symbol": f"{c}USDT",
            "precio": precio,
            "cambio_24h_pct": round(var_24h, 2),
            "dato_5m_valido": has_live_5m,
            "alineacion_5m": al_5m,
            "bb_1h": round(bb_1h_val, 2) if bb_1h_val is not None else None,
            "vol_5m_mult": round(vol_5m_val, 2) if vol_5m_val is not None else None,
            "taker_buy_pct": round(taker_val, 1) if taker_val is not None else None,
            "taker_buy_5m_real_pct": round(taker_real_5m, 1) if taker_real_5m is not None else None,
            "salto_verde_rojo": es_salto_vr,
            "carril": "SALTO_VERDE_ROJO" if es_salto_vr else "ROJO",
            "senales": "SALTO_VERDE_ROJO | IGNICION_COMPRIMIDA" if es_salto_vr else "PREGATILLO_CAZADOR",
            "stop_loss": sl_v,
            "tp1": tp1_v,
            "tp2": tp2_v,
            "dashboard_url": dash_url,
        }
        if extra_meta:
            item.update(extra_meta)
        return item

    pregatillo_5m: List[Dict[str, Any]] = []
    if "6_PREGATILLO_5M_CARRIL2" in wb.sheetnames:
        ws6 = wb["6_PREGATILLO_5M_CARRIL2"]
        for r in range(6, ws6.max_row + 1):
            raw_c1 = str(ws6.cell(r, 1).value or "").strip().upper()
            if not raw_c1 or raw_c1.startswith("2.") or raw_c1 == "RANK":
                break
            mon = normalize_coin(raw_c1)
            if not mon or (caz_coins and mon not in caz_coins):
                continue
            p_hoja = safe_float(ws6.cell(r, 2).value, 0.0)
            bb_hoja = safe_float(ws6.cell(r, 5).value, 0.0)
            al_hoja = str(ws6.cell(r, 6).value or "").strip()
            vol_hoja = safe_float(ws6.cell(r, 9).value, 0.0)
            taker_hoja = safe_float(ws6.cell(r, 10).value, 0.0)
            pregatillo_5m.append(
                enrich_coin(
                    mon,
                    precio_base=p_hoja,
                    bb_base=bb_hoja if bb_hoja > 0 else None,
                    vol_base=vol_hoja if vol_hoja > 0 else None,
                    taker_base=taker_hoja if taker_hoja > 0 else None,
                    alineacion_base=al_hoja or None,
                )
            )

    comprimidas: List[Dict[str, Any]] = []
    if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
        ws5b = wb["5B_COMPRIMIDAS_TRADER"]
        for r in range(5, ws5b.max_row + 1):
            mon = normalize_coin(ws5b.cell(r, 2).value)
            if not mon:
                break
            if caz_coins and mon not in caz_coins:
                continue
            estado_caz = str(ws5b.cell(r, 3).value or "").strip()
            bb_hoja = safe_float(ws5b.cell(r, 4).value, 0.0)
            p_hoja = safe_float(ws5b.cell(r, 7).value, 0.0)
            ob_hoja = safe_float(ws5b.cell(r, 9).value, 0.0)
            al_hoja = str(ws5b.cell(r, 10).value or "").strip()
            vol_hoja = safe_float(ws5b.cell(r, 13).value, 0.0)
            taker_est = round(min(95.0, max(5.0, (ob_hoja / (1.0 + ob_hoja)) * 100.0)), 1) if ob_hoja > 0 else None
            comprimidas.append(
                enrich_coin(
                    mon,
                    precio_base=p_hoja,
                    bb_base=bb_hoja if bb_hoja > 0 else None,
                    vol_base=vol_hoja if vol_hoja > 0 else None,
                    taker_base=taker_est,
                    alineacion_base=al_hoja or None,
                    extra_meta={"estado_cazador": estado_caz},
                )
            )

    ganadoras_hoy: List[Dict[str, Any]] = []
    if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames:
        ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
        for r in range(6, ws8.max_row + 1):
            c1 = str(ws8.cell(r, 1).value or "").strip().upper()
            mon = normalize_coin(ws8.cell(r, 2).value)
            if not c1 or c1.startswith("BLOQUE B") or not mon:
                break
            p_ini = safe_float(ws8.cell(r, 3).value, 0.0)
            p_act = safe_float(ws8.cell(r, 4).value, 0.0)
            sub_hoy = safe_float(ws8.cell(r, 5).value, 0.0)
            max_hoy = safe_float(ws8.cell(r, 7).value, sub_hoy)
            ganadoras_hoy.append(
                enrich_coin(
                    mon,
                    precio_base=p_act or p_ini,
                    var24_base=sub_hoy,
                    extra_meta={
                        "precio_inicial": p_ini,
                        "subida_hoy_pct": round(sub_hoy, 2),
                        "max_subida_hoy_pct": round(max_hoy, 2),
                    },
                )
            )

    saltos_map: Dict[str, Dict[str, Any]] = {}
    for entry in comprimidas + pregatillo_5m:
        if entry.get("salto_verde_rojo"):
            saltos_map[entry["coin"]] = dict(entry)

    for c_key, tm in tech_map.items():
        c = normalize_coin(c_key)
        if not c or (caz_coins and c not in caz_coins) or c in saltos_map:
            continue
        if tm.get("salto_verde_rojo") or (tm.get("evaluacion_ia") or {}).get("salto_verde_rojo"):
            saltos_map[c] = enrich_coin(c)

    for c_key, jm in por_json.items():
        c = normalize_coin(c_key)
        if not c or (caz_coins and c not in caz_coins) or c in saltos_map:
            continue
        cand = enrich_coin(c)
        if cand.get("salto_verde_rojo"):
            saltos_map[c] = cand

    saltos_verde_a_rojo = sorted(
        saltos_map.values(),
        key=lambda x: (-safe_float(x.get("vol_5m_mult"), 0.0), -safe_float(x.get("taker_buy_pct"), 0.0)),
    )

    return {
        "pregatillo_5m": pregatillo_5m,
        "comprimidas": comprimidas,
        "saltos_verde_a_rojo": saltos_verde_a_rojo,
        "ganadoras_hoy": ganadoras_hoy,
    }


def construir_resumen_telegram(
    wb: openpyxl.Workbook,
    caz_coins: set,
    caz_stats: Dict[str, Dict[str, Any]],
    df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]],
    json_ctx: Dict[str, Any],
    tech_map: Dict[str, Dict[str, Any]],
    excel_filename: str,
    btc_vivo: Optional[Dict[str, Any]] = None,
    saltos_vr: Optional[List[Dict[str, Any]]] = None,
    radar_vivo: Optional[List[Dict[str, Any]]] = None,
) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    btc = btc_vivo or {}
    if btc.get("btc_precio_vivo") is not None and (btc.get("btc_live_ok") or btc.get("btc_ticker_ok")):
        v5 = btc.get("btc_var_5m_pct")
        v24 = btc.get("btc_var_24h_pct")
        v5_s = f"{v5:+.2f}%" if isinstance(v5, (int, float)) else "N/D"
        v24_s = f"{v24:+.2f}%" if isinstance(v24, (int, float)) else "N/D"
        btc_line = f"₿ BTC Vivo: ${float(btc['btc_precio_vivo']):,.2f} (5m {v5_s} | 24h {v24_s} | {btc.get('btc_status')})"
    else:
        btc_line = f"₿ BTC: SIN DATO VIVO ({btc.get('btc_status') or 'ERROR_API'})"

    ganadoras: List[Tuple[str, float, float]] = []
    if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames:
        ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
        for r in range(6, min(ws8.max_row + 1, 50)):
            c1 = str(ws8.cell(r, 1).value or "").strip().upper()
            mon = normalize_coin(ws8.cell(r, 2).value)
            if not c1 or c1.startswith("BLOQUE B") or not mon:
                break
            p_act = safe_float(ws8.cell(r, 4).value, 0.0)
            if mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                p_act = tickers_24h[mon]["lastPrice"]
            sub_pct = safe_float(ws8.cell(r, 7).value, safe_float(ws8.cell(r, 5).value, 0.0))
            ganadoras.append((mon, sub_pct, p_act))
    ganadoras.sort(key=lambda x: -x[1])
    top_winners = ganadoras[:4]

    valid_reg = df_reg[df_reg["Moneda_Norm"].isin(caz_coins)].copy() if not df_reg.empty else pd.DataFrame()
    if not valid_reg.empty:
        valid_reg = valid_reg.sort_values("Fecha_dt", ascending=False)

    def pick_two_by_color(cat_name: str) -> List[Tuple[str, float, float, str]]:
        if valid_reg.empty:
            return []
        sub_df = valid_reg[valid_reg["Cat_Norm"] == cat_name]
        picked: List[Tuple[str, float, float, str]] = []
        seen = set()
        for _, row in sub_df.iterrows():
            m = normalize_coin(row["Moneda_Norm"])
            if not m or m in seen:
                continue
            seen.add(m)
            p_val = safe_float(row.get("Precio Inicial ($)"), 0.0)
            chg_val = safe_float(row.get("Var. 24h Detec. (%)"), 0.0)
            if m in tickers_24h and tickers_24h[m]["lastPrice"] > 0:
                p_val = tickers_24h[m]["lastPrice"]
                chg_val = tickers_24h[m]["priceChangePercent"]
            elif m in json_ctx.get("por_moneda", {}):
                j_item = json_ctx["por_moneda"][m]
                if j_item.get("precio_inicial", 0) > 0:
                    p_val = safe_float(j_item["precio_inicial"])
                chg_val = safe_float(j_item["var_24h"])
            estado_ia = tech_map.get(m, {}).get("evaluacion_ia", {}).get("estado_candidata", "")
            picked.append((m, chg_val, p_val, estado_ia))
            if len(picked) >= 2:
                break
        return picked

    verdes_2 = pick_two_by_color("VERDE")
    amarillas_2 = pick_two_by_color("AMARILLA")
    rojas_2 = pick_two_by_color("ROJA")

    def fmt_price(p: float) -> str:
        if p <= 0:
            return "-"
        return f"${p:.6f}" if p < 0.05 else f"${p:.4f}"

    js_list = ", ".join(json_ctx.get("archivos_json", [])) or "ninguno"
    lines = [
        f"⚡ REPORTE BLINDADO EN VIVO v5.8 (SPOT PURO) • {ts}",
        btc_line,
        f"📘 Excel: {excel_filename} | JSONs: {js_list}",
        f"🎯 Espejo Cazador: {len(caz_coins)} monedas | Radar Vivo: {len(radar_vivo or [])} | Saltos V→R: {len(saltos_vr or [])}",
        "",
        "🏆 GANADORAS DESTACADAS:",
    ]
    if top_winners:
        for idx_w, (m, sub_p, pr) in enumerate(top_winners, start=1):
            lines.append(f"  {idx_w}. {m} • +{sub_p:.1f}% • {fmt_price(pr)}")
    else:
        lines.append("  • Sin ganadoras nuevas en este corte")

    if radar_vivo:
        lines.append("")
        lines.append("📡 RADAR VIVO BINANCE (Ignición temprana limpia):")
        for rv in radar_vivo[:4]:
            tag_bov = "⭐BÓVEDA" if rv.get("en_boveda_cazador") else "🌐VIVO"
            lines.append(f"  • {rv['coin']} [{tag_bov}] • {fmt_price(rv['precio'])} • +{rv['cambio_24h_pct']:.1f}% 24h")

    if saltos_vr:
        lines.append("")
        lines.append("⚡ SALTO DIRECTO VERDE → ROJO (Comprimidas en ignición):")
        for s_it in saltos_vr[:4]:
            m = s_it.get("coin", "?")
            pr = safe_float(s_it.get("precio"), 0.0)
            vol_m = safe_float(s_it.get("vol_5m_mult"), 0.0)
            tk_real = s_it.get("taker_buy_5m_real_pct")
            tk_b = safe_float(tk_real if tk_real is not None else s_it.get("taker_buy_pct"), 0.0)
            tk_lbl = "Taker5m" if tk_real is not None else "Taker"
            bb_w = safe_float(s_it.get("bb_1h"), 0.0)
            lines.append(f"  • {m} • {fmt_price(pr)} • Vol {vol_m:.2f}x • {tk_lbl} {tk_b:.0f}% • BB1H {bb_w:.1f}%")

    lines.append("")
    lines.append("🟢 VERDE (2 destacadas):")
    for m, chg, pr, est in verdes_2:
        st = caz_stats.get(m, {})
        suf = f" [{est}]" if est else ""
        lines.append(f"  • {m} • {fmt_price(pr)} (24h {chg:+.1f}%) • {st.get('veces_verde', 0)}V/{st.get('veces_roja', 0)}R{suf}")

    lines.append("")
    lines.append("🟡 AMARILLA (2 destacadas):")
    for m, chg, pr, est in amarillas_2:
        st = caz_stats.get(m, {})
        suf = f" [{est}]" if est else ""
        lines.append(f"  • {m} • {fmt_price(pr)} (24h {chg:+.1f}%) • {st.get('veces_amarilla', 0)}A/{st.get('veces_roja', 0)}R{suf}")

    lines.append("")
    lines.append("🔴 ROJA / TESOROS (2 destacadas):")
    for m, chg, pr, est in rojas_2:
        st = caz_stats.get(m, {})
        suf = f" [{est}]" if est else ""
        lines.append(f"  • {m} • {fmt_price(pr)} (24h {chg:+.1f}%) • {st.get('veces_roja', 0)}R{suf}")

    return "\n".join(lines)


def guardar_estado_json_vivo(
    state_path: Path,
    wb: openpyxl.Workbook,
    caz_coins: set,
    caz_stats: Dict[str, Dict[str, Any]],
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
    json_ctx: Dict[str, Any],
    chain_metrics: Dict[str, int],
    btc_vivo: Dict[str, Any],
    dry_run: bool = False,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    logger.info("[4/4] Guardando estado JSON atómico y preparando envío a Telegram...")
    now_art = ahora_art()
    corte_art = now_art.strftime("%Y-%m-%d %H:%M:%S ART")
    id_ciclo = f"PE-{now_art.strftime('%Y%m%d-%H%M%S')}"
    cadena_v12 = _extraer_cadena_v12_desde_libro(wb, caz_coins, caz_stats, tickers_24h, tech_map, json_ctx)
    radar_vivo = construir_radar_vivo_binance(tickers_24h, caz_coins, tech_map, top_n=15)
    saltos_vr = cadena_v12.get("saltos_verde_a_rojo", [])
    saltos_set = {x["coin"] for x in saltos_vr if x.get("coin")}

    activos_map: Dict[str, Dict[str, Any]] = {}

    for coin, tm in tech_map.items():
        c = normalize_coin(coin)
        if not c:
            continue
        item = dict(tm)
        item["coin"] = c
        item["symbol"] = f"{c}USDT"
        if c in saltos_set:
            item["salto_verde_rojo"] = True
            item["carril"] = "SALTO_VERDE_ROJO"
        item.setdefault("dashboard_url", construir_url_dashboard(f"{c}USDT", safe_float(item.get("precio")), safe_float(item.get("cambio_24h_pct"))))
        activos_map[c] = item

    for section_key in ("saltos_verde_a_rojo", "pregatillo_5m", "comprimidas", "ganadoras_hoy"):
        for entry in cadena_v12.get(section_key, []):
            c = normalize_coin(entry.get("coin"))
            if not c:
                continue
            es_salto = bool(entry.get("salto_verde_rojo")) or (c in saltos_set)
            if c not in activos_map:
                activos_map[c] = {
                    "coin": c,
                    "symbol": f"{c}USDT",
                    "precio": safe_float(entry.get("precio")),
                    "cambio_24h_pct": safe_float(entry.get("cambio_24h_pct")),
                    "dato_5m_valido": bool(entry.get("dato_5m_valido", False)),
                    "alineacion_5m": entry.get("alineacion_5m", "N/D"),
                    "bb_1h": entry.get("bb_1h"),
                    "vol_5m_mult": entry.get("vol_5m_mult"),
                    "taker_buy_pct": entry.get("taker_buy_pct"),
                    "taker_buy_5m_real_pct": entry.get("taker_buy_5m_real_pct"),
                    "salto_verde_rojo": es_salto,
                    "carril": "SALTO_VERDE_ROJO" if es_salto else "ROJO",
                    "stop_loss": entry.get("stop_loss"),
                    "tp1": entry.get("tp1"),
                    "tp2": entry.get("tp2"),
                    "dashboard_url": entry.get("dashboard_url") or construir_url_dashboard(f"{c}USDT", safe_float(entry.get("precio")), safe_float(entry.get("cambio_24h_pct"))),
                    "origen_cadena": section_key,
                }
            else:
                if entry.get("dato_5m_valido") and not activos_map[c].get("dato_5m_valido"):
                    activos_map[c]["dato_5m_valido"] = True
                    activos_map[c]["alineacion_5m"] = entry.get("alineacion_5m")
                    activos_map[c]["bb_1h"] = entry.get("bb_1h")
                    activos_map[c]["vol_5m_mult"] = entry.get("vol_5m_mult")
                    activos_map[c]["taker_buy_pct"] = entry.get("taker_buy_pct")
                    activos_map[c]["taker_buy_5m_real_pct"] = entry.get("taker_buy_5m_real_pct")
                if es_salto:
                    activos_map[c]["salto_verde_rojo"] = True
                    activos_map[c]["carril"] = "SALTO_VERDE_ROJO"
                activos_map[c].setdefault("dashboard_url", entry.get("dashboard_url"))

    for rv in radar_vivo:
        c = rv["coin"]
        if c not in activos_map:
            activos_map[c] = {
                "coin": c,
                "symbol": rv["symbol"],
                "precio": rv["precio"],
                "cambio_24h_pct": rv["cambio_24h_pct"],
                "dato_5m_valido": rv["dato_5m_valido"],
                "alineacion_5m": "N/D",
                "bb_1h": None,
                "vol_5m_mult": rv["vol_5m_mult"],
                "taker_buy_pct": rv["taker_buy_pct"],
                "taker_buy_5m_real_pct": rv.get("taker_buy_5m_real_pct"),
                "salto_verde_rojo": False,
                "carril": "RADAR_VIVO_BINANCE",
                "prioridad_radar": rv["prioridad_radar"],
                "stop_loss": rv["stop_loss"],
                "tp1": rv["tp1"],
                "dashboard_url": rv["dashboard_url"],
                "origen_cadena": "radar_vivo_binance",
            }
        else:
            activos_map[c]["en_radar_vivo_binance"] = True
            activos_map[c]["prioridad_radar"] = rv["prioridad_radar"]

    for coin, info in json_ctx.get("por_moneda", {}).items():
        c = normalize_coin(coin)
        if not c or c in activos_map:
            continue
        if tickers_24h and c not in tickers_24h:
            continue
        p_val = safe_float(info.get("precio_inicial"))
        chg_val = safe_float(info.get("var_24h"))
        if c in tickers_24h:
            p_val = safe_float(tickers_24h[c].get("lastPrice")) or p_val
            chg_val = safe_float(tickers_24h[c].get("priceChangePercent"))
        es_salto = bool(info.get("salto_verde_rojo")) or (c in saltos_set)
        sl_v, tp1_v, tp2_v = calcular_niveles_spot(p_val)
        dato_ok = bool(info.get("dato_5m_valido", False))
        activos_map[c] = {
            "coin": c,
            "symbol": f"{c}USDT",
            "precio": p_val,
            "cambio_24h_pct": chg_val,
            "dato_5m_valido": dato_ok,
            "alineacion_5m": info.get("alineacion_5m", "N/D") if dato_ok else "N/D",
            "bb_1h": info.get("bb_1h") if dato_ok else None,
            "vol_5m_mult": info.get("vol_5m_mult") if dato_ok else None,
            "taker_buy_pct": info.get("taker_buy_pct") if dato_ok else None,
            "salto_verde_rojo": es_salto,
            "carril": "SALTO_VERDE_ROJO" if es_salto else "ROJO",
            "stop_loss": sl_v,
            "tp1": tp1_v,
            "tp2": tp2_v,
            "dashboard_url": info.get("dashboard_url") or construir_url_dashboard(f"{c}USDT", p_val, chg_val),
            "origen_json": info.get("origen_json"),
        }

    if not activos_map and tickers_24h:
        for coin in WATCHLIST_DEFAULT:
            c = normalize_coin(coin)
            if c in tickers_24h:
                t = tickers_24h[c]
                p_val = safe_float(t.get("lastPrice"))
                chg_val = safe_float(t.get("priceChangePercent"))
                sl_v, tp1_v, tp2_v = calcular_niveles_spot(p_val)
                activos_map[c] = {
                    "coin": c,
                    "symbol": f"{c}USDT",
                    "precio": p_val,
                    "cambio_24h_pct": chg_val,
                    "dato_5m_valido": False,
                    "alineacion_5m": "N/D",
                    "bb_1h": None,
                    "vol_5m_mult": None,
                    "taker_buy_pct": None,
                    "salto_verde_rojo": False,
                    "carril": "ROJO",
                    "stop_loss": sl_v,
                    "tp1": tp1_v,
                    "tp2": tp2_v,
                    "dashboard_url": construir_url_dashboard(f"{c}USDT", p_val, chg_val),
                    "origen_ticker": "binance_watchlist",
                }

    purgadas_inactivas = 0
    if tickers_24h:
        antes = len(activos_map)
        activos_map = {
            k: v for k, v in activos_map.items()
            if k in tickers_24h and safe_float(tickers_24h[k].get("lastPrice"), 0.0) > 0
        }
        purgadas_inactivas = antes - len(activos_map)
        if purgadas_inactivas > 0:
            logger.info("Purgadas %d monedas viejas/deslistadas sin ticker vivo en Binance.", purgadas_inactivas)

    activos = [activos_map[k] for k in sorted(activos_map.keys())]

    payload = {
        "id_ciclo": id_ciclo,
        "motor": BOT_NAME,
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "actualizado_art": corte_art,
        "corte_vivo_art": corte_art,
        "corte_cazador_art": json_ctx.get("corte_cazador_art", ""),
        "btc_vivo": btc_vivo,
        "spot_puro_only": True,
        "excluidos_sinteticos_count": len(EXCLUDED_SYNTHETIC_B),
        "purgadas_inactivas_count": purgadas_inactivas,
        "dashboard_base_url": DASHBOARD_BASE_URL,
        "jsons_conectados": json_ctx.get("archivos_json", []),
        "metricas_cadena_excel": chain_metrics,
        "total_activos": len(activos),
        "total_radar_vivo_binance": len(radar_vivo),
        "total_saltos_verde_a_rojo": len(saltos_vr),
        "radar_vivo_binance": radar_vivo,
        "saltos_verde_a_rojo": saltos_vr,
        "activos": activos,
        "cadena_v12": cadena_v12,
    }

    if dry_run:
        logger.info("Modo --dry-run: %d activos, %d radar_vivo_binance, %d saltos V->R.", len(activos), len(radar_vivo), len(saltos_vr))
        return saltos_vr, radar_vivo

    escribir_json_atomico(state_path, payload)
    logger.info("Guardado %s de forma atómica (%d activos | %d radar vivo | %d saltos V->R).", state_path.name, len(activos), len(radar_vivo), len(saltos_vr))
    return saltos_vr, radar_vivo


def _resolver_o_inicializar_excel(excel_path: Path) -> Tuple[Path, openpyxl.Workbook, bool]:
    if excel_path.exists():
        return excel_path, openpyxl.load_workbook(excel_path), True

    candidatos = sorted(Path(".").glob("*AUDITORIA_MAESTRA*.xlsx"))
    if candidatos:
        chosen = candidatos[-1]
        logger.info("Usando libro maestro detectado en raíz: %s", chosen.name)
        return chosen, openpyxl.load_workbook(chosen), True

    logger.warning("No se encontró %s en el repositorio; creando libro operativo mínimo en memoria.", excel_path.name)
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "0_DASHBOARD_EJECUTIVO"
    ws10 = wb.create_sheet("10_CAZADOR_Y_EMBUDO")
    ws10.append(["Fecha", "Moneda", "Catalogación", "Prob_IA", "Precio Inicial ($)", "Timeframe", "Accion", "Madurez", "Detalle", "Reps"])
    return excel_path, wb, False


def _seleccionar_candidatas_tech_scan(
    wb: openpyxl.Workbook,
    caz_coins: set,
    tickers_24h: Dict[str, Dict[str, float]],
    json_ctx: Dict[str, Any],
    df_reg: Optional[pd.DataFrame] = None,
    max_coins: int = MAX_TECH_SCAN_COINS,
) -> List[str]:
    prioridad: List[str] = []
    seen: Set[str] = set()

    def add_coin(raw: Any) -> None:
        c = normalize_coin(raw)
        if c and c not in seen and (not tickers_24h or c in tickers_24h):
            seen.add(c)
            prioridad.append(c)

    if df_reg is not None and not df_reg.empty:
        _, rojas_hoy = obtener_rojas_ultimo_corte(df_reg, caz_coins)
        for c in rojas_hoy:
            add_coin(c)

    for c in json_ctx.get("por_moneda", {}).keys():
        add_coin(c)

    for sheet_name, col_idx, start_r in (("5B_COMPRIMIDAS_TRADER", 2, 5), ("6_PREGATILLO_5M_CARRIL2", 1, 6)):
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for r in range(start_r, min(ws.max_row + 1, start_r + 30)):
                val = str(ws.cell(r, col_idx).value or "").strip().upper()
                if not val or val.startswith("2.") or val in ("MONEDA", "RANK"):
                    break
                add_coin(val)

    if tickers_24h:
        radar_tmp = construir_radar_vivo_binance(tickers_24h, caz_coins, {}, top_n=10)
        for rv in radar_tmp:
            add_coin(rv["coin"])

    for w in WATCHLIST_DEFAULT:
        add_coin(w)

    return prioridad[:max_coins]


def ejecutar_ciclo(
    excel_path: Path,
    cazador_path: Path,
    signals_json: Path,
    state_json: Path = Path(DEFAULT_STATE_JSON_FILE),
    extra_jsons: Optional[List[Path]] = None,
    output_path: Optional[Path] = None,
    use_binance: bool = True,
    use_telegram: bool = True,
    use_tech_scan: bool = False,
    chat_id: str = DEFAULT_CHAT_ID,
    thread_id: Optional[int] = DEFAULT_THREAD_ID,
    dry_run: bool = False,
) -> Path:
    logger.info("=== Iniciando ciclo %s ===", BOT_NAME)
    target_excel, wb, existed_excel = _resolver_o_inicializar_excel(excel_path)
    save_target = output_path or target_excel

    logger.info("[1/4] Leyendo archivos JSON tácticos (Cazador V6 en solo lectura)...")
    json_ctx = cargar_y_sincronizar_jsons(
        primary_signals=signals_json,
        state_json=state_json,
        cazador_xlsx=cazador_path,
        extra_jsons=extra_jsons,
        dry_run=dry_run,
    )
    caz_coins, caz_stats, df_reg = cargar_espejo_cazador(cazador_path, master_xlsx=target_excel if existed_excel else None)
    logger.info("Universo Cazador: %d monedas | JSONs: %d (%d items).", len(caz_coins), len(json_ctx["archivos_json"]), json_ctx["total_items_json"])

    tickers_24h: Dict[str, Dict[str, float]] = {}
    tech_map: Dict[str, Dict[str, Any]] = {}
    client: Optional[BinanceSpotClient] = None
    if use_binance:
        logger.info("[2/4] Consultando mercado Binance Spot (tickers 24h)...")
        client = BinanceSpotClient()
        try:
            tickers_24h = client.get_all_24h_tickers()
            logger.info("Tickers 24h USDT obtenidos: %d pares.", len(tickers_24h))
        except Exception as exc:
            logger.warning("No se pudieron descargar tickers 24h de Binance (%s); continúa con datos locales.", exc)

        if use_tech_scan and tickers_24h:
            candidatas = _seleccionar_candidatas_tech_scan(wb, caz_coins, tickers_24h, json_ctx, df_reg=df_reg)
            logger.info(
                "Escaneo técnico paralelo (%d workers) sobre %d monedas: %s",
                TECH_SCAN_WORKERS, len(candidatas), ", ".join(candidatas),
            )
            with concurrent.futures.ThreadPoolExecutor(max_workers=TECH_SCAN_WORKERS) as pool:
                future_map = {
                    pool.submit(analizar_simbolo_tecnico, client, f"{coin}USDT", tickers_24h.get(coin)): coin
                    for coin in candidatas
                }
                for fut in concurrent.futures.as_completed(future_map):
                    coin = future_map[fut]
                    try:
                        tech_map[coin] = fut.result()
                    except Exception as exc:
                        logger.warning("Fallo escaneo técnico en %sUSDT: %s", coin, exc)

    btc_vivo = obtener_estado_btc_vivo(tickers_24h, client=client if use_binance else None)

    logger.info("[3/4] Actualizando libro maestro v12 y hojas operativas...")
    sincronizar_cazador_en_libro_v12(wb, json_ctx, tickers_24h)
    chain_metrics = actualizar_libro_en_vivo(wb, caz_coins, caz_stats, df_reg, tickers_24h, json_ctx, tech_map, btc_vivo=btc_vivo)
    chain_metrics.update(sincronizar_y_ordenar_todo_v54(wb, caz_coins, caz_stats, df_reg, tickers_24h, tech_map))

    if not dry_run:
        guardar_excel_atomico(wb, save_target)
        logger.info("Excel guardado de forma atómica en: %s", save_target)

    saltos_vr, radar_vivo = guardar_estado_json_vivo(
        state_path=state_json,
        wb=wb,
        caz_coins=caz_coins,
        caz_stats=caz_stats,
        tickers_24h=tickers_24h,
        tech_map=tech_map,
        json_ctx=json_ctx,
        chain_metrics=chain_metrics,
        btc_vivo=btc_vivo,
        dry_run=dry_run,
    )

    if use_telegram and not dry_run:
        token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
        cid, tid = parse_telegram_target(chat_id, thread_id)
        notifier = TelegramNotifier(token=token, chat_id=cid, thread_id=tid)
        if notifier.enabled:
            resumen_txt = construir_resumen_telegram(
                wb=wb,
                caz_coins=caz_coins,
                caz_stats=caz_stats,
                df_reg=df_reg,
                tickers_24h=tickers_24h,
                json_ctx=json_ctx,
                tech_map=tech_map,
                excel_filename=save_target.name,
                btc_vivo=btc_vivo,
                saltos_vr=saltos_vr,
                radar_vivo=radar_vivo,
            )
            if save_target.exists():
                notifier.send_document(save_target, caption=f"📘 {save_target.name} • {ahora_art().strftime('%Y-%m-%d %H:%M ART')}")
                time.sleep(1.0)
            ok_msg = notifier.send_message(resumen_txt)
            logger.info("Envío Telegram (chat=%s, topic=%s): %s", cid, tid, "OK" if ok_msg else "OMITIDO/FALLIDO")
        else:
            logger.info("TELEGRAM_BOT_TOKEN no configurado; se omite envío a Telegram.")

    logger.info("=== Ciclo finalizado correctamente ===")
    return save_target


def main() -> None:
    parser = argparse.ArgumentParser(description="Bot Pre-Explosión v3 Sincronizado (v5.8)")
    parser.add_argument("--once", action="store_true", help="Ejecuta un único ciclo y termina.")
    parser.add_argument("--tech-scan", action="store_true", help="Activa el análisis técnico multi-timeframe y libro de órdenes.")
    parser.add_argument("--thread-id", type=int, default=DEFAULT_THREAD_ID, help="ID del tópico de Telegram (ej. 2464).")
    parser.add_argument("--chat-id", type=str, default=DEFAULT_CHAT_ID, help="ID del grupo/canal de Telegram.")
    parser.add_argument("--excel", type=str, default=DEFAULT_EXCEL_FILE, help="Ruta del Excel maestro v12.")
    parser.add_argument("--cazador", type=str, default=DEFAULT_CAZADOR_FILE, help="Ruta del Excel de Cazador Táctico (solo lectura).")
    parser.add_argument("--signals", type=str, default=DEFAULT_SIGNALS_FILE, help="Ruta de senales_en_vivo.json.")
    parser.add_argument("--state-json", type=str, default=DEFAULT_STATE_JSON_FILE, help="Ruta de estado_alertas_cripto.json.")
    parser.add_argument("--extra-json", action="append", default=[], help="JSONs adicionales a ingerir.")
    parser.add_argument("--output", type=str, default="", help="Ruta alternativa de salida para el Excel.")
    parser.add_argument("--no-binance", action="store_true", help="Desactiva consultas en vivo a Binance.")
    parser.add_argument("--no-telegram", action="store_true", help="Desactiva notificaciones a Telegram.")
    parser.add_argument("--dry-run", action="store_true", help="Simula ejecución sin sobrescribir archivos ni enviar Telegram.")
    parser.add_argument("--interval", type=float, default=DEFAULT_INTERVAL_MIN, help="Intervalo en minutos para modo continuo.")
    args = parser.parse_args()

    excel_p = Path(args.excel)
    cazador_p = Path(args.cazador)
    signals_p = Path(args.signals)
    state_p = Path(args.state_json)
    extra_p = [Path(x) for x in args.extra_json if x]
    out_p = Path(args.output) if args.output.strip() else None

    if args.once:
        ejecutar_ciclo(
            excel_path=excel_p,
            cazador_path=cazador_p,
            signals_json=signals_p,
            state_json=state_p,
            extra_jsons=extra_p,
            output_path=out_p,
            use_binance=not args.no_binance,
            use_telegram=not args.no_telegram,
            use_tech_scan=args.tech_scan,
            chat_id=args.chat_id,
            thread_id=args.thread_id,
            dry_run=args.dry_run,
        )
        return

    sleep_secs = max(60, int(args.interval * 60))
    while True:
        try:
            ejecutar_ciclo(
                excel_path=excel_p,
                cazador_path=cazador_p,
                signals_json=signals_p,
                state_json=state_p,
                extra_jsons=extra_p,
                output_path=out_p,
                use_binance=not args.no_binance,
                use_telegram=not args.no_telegram,
                use_tech_scan=args.tech_scan,
                chat_id=args.chat_id,
                thread_id=args.thread_id,
                dry_run=args.dry_run,
            )
        except Exception as exc:
            logger.exception("Error inesperado en ciclo continuo: %s", exc)
        logger.info("Esperando %d segundos para el próximo ciclo...", sleep_secs)
        time.sleep(sleep_secs)


if __name__ == "__main__":
    main()
