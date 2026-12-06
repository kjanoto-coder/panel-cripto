#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bot_pre_explosion.py — ETAPA 2 (V8.6 SINCRONIZACIÓN TOTAL E1 <-> E2 <-> GANADORAS BINANCE)
PASO 1 APLICADO: Solo ingresa monedas provenientes de Cazador Táctico (sin relleno de Spot).
"""

import sys
import json
import os
import re
import html
import glob
import time
import logging
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, date, timezone, timedelta

import requests
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference

try:
    from google import genai
except Exception:
    genai = None

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("bot_pre_explosion")

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL Y VARIABLES DE ENTORNO
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (
    os.getenv("TOPIC_ID_PRE_EXPLOSION")
    or os.getenv("TELEGRAM_MESSAGE_THREAD_ID")
    or os.getenv("TOPIC_ID_CENTRAL")
    or "1"
).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()

MAX_WORKERS_BINANCE = max(2, min(12, int(os.getenv("MAX_WORKERS_BINANCE", "8"))))
BORRAR_DUPLICADOS_EXCEL = os.getenv("BORRAR_DUPLICADOS_EXCEL", "0").strip() in ("1", "true", "TRUE", "yes", "YES")

HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
HISTORIAL_PERLAS_FILE = "historial_perlas.json"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"
EXCEL_CAZADOR_FILE = "HISTORICO_CAZADOR_TACTICO.xlsx"

REPORTE_IA_PRE_FILE = "reporte_ia_pre_explosion.json"
EXCEL_PRE_FILE = "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v2.xlsx"

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]

# Reglas operativas, rotación y ciclo de vida
UMBRAL_GRADUACION_E1 = 90.0
UMBRAL_GANADORA_PCT = 8.0
UMBRAL_EXPLOSION_24H_PCT = 15.0
MAX_VAR_24H_ANTES_EXPLOSION = 12.0
UMBRAL_STOP_INVALIDACION_PCT = -7.0
VENTANA_MADURACION_DIAS = 30
MAX_HORAS_EN_ROJO_SIN_DETONAR = 168.0
MAX_PRECIO_SPOT_USD = 100.0

# Objetivos calibrados
STOP_LOSS_PRECISION_PCT = -0.035
TP1_MEDIANA_ROJAS_PCT = 0.155
TP2_MEDIA_ROJAS_PCT = 0.235

# Umbrales base de Checklist en 3 niveles
CHECKLIST_MIN_APARICIONES = 4
CHECKLIST_MIN_PROB_REBOTE = 0.60
CHECKLIST_EXIGIR_ESCALO = "SÍ"
CHECKLIST_EXIGIR_NO_AGOTADA = "SÍ"

# Topes anti-FOMO y liquidez por bloque
MAX_SUBIDA_VERDE_BLOQUE_VERDE = 6.5
MAX_SUBIDA_24H_BLOQUE_VERDE = 11.5
MAX_SUBIDA_VERDE_BLOQUE_AMARILLO = 6.8
MAX_SUBIDA_24H_BLOQUE_AMARILLO = 9.5
MAX_SUBIDA_VERDE_BLOQUE_ROJO = 8.5
MAX_SUBIDA_24H_BLOQUE_ROJO = 12.0
MIN_VAR_24H_OPERABLE = -6.0
MIN_VOLUMEN_24H_MILLONES = 0.40

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "BUSD", "AEUR", "EURI",
    "USD1", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "PAXG", "XAUT", "U", "USDG",
    "USDS", "PYUSD", "GUSD", "SUSD", "FRAX", "CREAM", "EPX", "FOR", "VGX", "WNXM",
    "BOND", "LOOM", "OAX", "MULTI", "KP3R", "AKRO", "BLZ", "WRX", "GBP", "TRY",
    "BRL", "ARS", "WBTC", "WETH", "WBETH", "STETH", "BETH",
    "MVLLB", "USARB", "QNTB", "LITEB", "CRDOB", "CBRSB", "SOXLB", "SOXSB",
    "SHAZB", "DJTB", "UVXYB", "ALABB", "SKDDB", "AAOIB", "AAPLB", "SNXXB", "MSTRB",
    "MINIMAXB", "KORUB", "SKUUB", "MUUB", "CRWDB", "NBISB", "ANTB", "AXTIB",
    "LLYB", "BRKBB", "FRHCB", "MRNAB", "CYPHB", "SNDKB", "SQQQB", "BOTB",
    "FLNCB", "INTWB", "PLTRB", "ZHIPUB", "BBB", "BNCB",
}

_CACHE_TECNICO = {}

# ==============================================================================
# 2. UTILIDADES DE FECHA, FORMATO, NORMALIZACIÓN Y FILTRO SPOT PURO
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(TZ_ART)

def _extraer_dt_art(ctx_o_dt) -> datetime:
    if isinstance(ctx_o_dt, dict):
        dt = ctx_o_dt.get("dt_art")
        return dt if isinstance(dt, datetime) else ahora_art()
    if isinstance(ctx_o_dt, datetime):
        return ctx_o_dt
    return ahora_art()

def _parsear_fecha(val) -> date:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, str):
        s = val.strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
            try:
                return datetime.strptime(s[:10], fmt).date()
            except ValueError:
                continue
    return ahora_art().date()

def _parsear_ts_art(val, fallback: datetime) -> datetime:
    if not val:
        return fallback
    s = str(val).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d"):
        try:
            dt = datetime.strptime(s[:len(fmt)], fmt)
            return dt.replace(tzinfo=TZ_ART)
        except ValueError:
            continue
    return fallback

def formatear_precio(p) -> str:
    if p is None or p <= 0:
        return "$0.00"
    if p >= 100:
        return f"${p:,.2f}"
    if p >= 1.0:
        return f"${p:.4f}"
    if p >= 0.01:
        return f"${p:.5f}"
    if p >= 0.0001:
        return f"${p:.6f}"
    return f"${p:.8f}"

def _formatear_ratio_vol(ratio: float) -> str:
    r = max(0.0, float(ratio or 0.0))
    if r >= 0.05:
        return f"{r:.2f}x"
    if r > 0.0:
        return f"{r:.3f}x"
    return "0.00x"

def _normalizar_sym_base(raw):
    if raw is None:
        return "", ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    base = s[:-4] if s.endswith("USDT") else s
    if not base or not base.isalnum() or base in EXCL_BASE:
        return "", ""
    if any(base.endswith(suf) and len(base) > 4 for suf in ("UP", "DOWN", "BULL", "BEAR")):
        return "", ""
    if len(base) == 5 and base.endswith("B") and base not in ("BELTB", "BCHAB"):
        return "", ""
    if len(base) >= 6 and base.endswith("B"):
        return "", ""
    return f"{base}USDT", base

def _a_float_seguro(val, default=0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return default if pd.isna(val) else float(val)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if m:
        try:
            f = float(m.group(0))
            return default if pd.isna(f) else f
        except Exception:
            return default
    return default

def _normalizar_pct_100(val, default=75.0) -> float:
    v = _a_float_seguro(val, default)
    if 0.0 < v <= 1.0:
        return round(v * 100.0, 1)
    return round(v, 1)

def _normalizar_ratio_0_1(val, default=0.5) -> float:
    v = _a_float_seguro(val, default)
    if v > 1.0:
        return round(v / 100.0, 4)
    return round(v, 4)

def _a_int_seguro(val, default=0) -> int:
    f = _a_float_seguro(val, float(default))
    try:
        return default if pd.isna(f) else int(round(f))
    except Exception:
        return default

def _limpiar_html_seguro(texto: str) -> str:
    s = str(texto or "")
    if len(s) <= 4000:
        return s
    corte = s.rfind("\n", 0, 3950)
    if corte < 1000:
        corte = 3950
    recortado = s[:corte]
    for tag in ("b", "i", "code", "pre"):
        opens = len(re.findall(rf"<{tag}(?:\s|>)", recortado, flags=re.IGNORECASE))
        closes = len(re.findall(rf"</{tag}\s*>", recortado, flags=re.IGNORECASE))
        if opens > closes:
            recortado += f"</{tag}>" * (opens - closes)
    return recortado + "\n<i>…(mensaje truncado por longitud)</i>"

def _peticion_binance_segura(session: requests.Session, url: str, params: dict = None, timeout: float = 8.0, reintentos: int = 2):
    for intento in range(reintentos + 1):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 429:
                time.sleep(0.5 * (intento + 1))
                continue
            if r.status_code >= 500 and intento < reintentos:
                time.sleep(0.35 * (intento + 1))
                continue
            return r
        except Exception:
            if intento < reintentos:
                time.sleep(0.25 * (intento + 1))
                continue
            return None
    return None

def _buscar_columna(df: pd.DataFrame, candidatas: tuple):
    if df is None or df.empty:
        return None
    mapa = {str(c).strip().upper(): c for c in df.columns}
    for cand in candidatas:
        if cand.upper() in mapa:
            return mapa[cand.upper()]
    return None

# ==============================================================================
# 3. CONEXIÓN A BINANCE, GATILLO 15M (MA7/25/99 + MACD) Y ORDER BOOK EN VIVO
# ==============================================================================
def crear_sesion_binance() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json",
        "Cache-Control": "no-cache",
    })
    pool_size = max(24, MAX_WORKERS_BINANCE * 3)
    adapter = requests.adapters.HTTPAdapter(pool_connections=pool_size, pool_maxsize=pool_size)
    s.mount("https://", adapter)
    return s

def obtener_datos_binance(session: requests.Session):
    _CACHE_TECNICO.clear()
    spot_activos, tickers_spot, vol_futuros = set(), [], {}
    for url in [
        "https://api.binance.com/api/v3/exchangeInfo",
        "https://data-api.binance.vision/api/v3/exchangeInfo",
    ]:
        try:
            res = session.get(url, timeout=12)
            if res.status_code == 200:
                spot_activos = {
                    s["symbol"]
                    for s in res.json().get("symbols", [])
                    if s.get("status") == "TRADING" and s.get("quoteAsset") == "USDT"
                }
                if spot_activos:
                    break
        except Exception:
            continue
    for url in [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr",
    ]:
        try:
            r = session.get(url, timeout=15)
            if r.status_code == 200 and isinstance(r.json(), list) and r.json():
                tickers_spot = r.json()
                break
        except Exception:
            continue
    try:
        rf = session.get("https://fapi.binance.com/fapi/v1/ticker/24hr", timeout=10)
        if rf.status_code == 200 and isinstance(rf.json(), list):
            for item in rf.json():
                sym = item.get("symbol", "")
                if sym.endswith("USDT"):
                    vol_futuros[sym] = float(item.get("quoteVolume", 0))
    except Exception:
        pass
    return spot_activos, tickers_spot, vol_futuros

def calcular_rsi(cierres: list, p: int = 14) -> float:
    if len(cierres) <= p:
        return 50.0
    deltas = [cierres[i] - cierres[i - 1] for i in range(1, len(cierres))]
    g = [d if d > 0 else 0.0 for d in deltas]
    per = [-d if d < 0 else 0.0 for d in deltas]
    ag, ap = sum(g[:p]) / p, sum(per[:p]) / p
    for i in range(p, len(g)):
        ag = (ag * (p - 1) + g[i]) / p
        ap = (ap * (p - 1) + per[i]) / p
    return 100.0 if ap == 0 else round(100.0 - (100.0 / (1.0 + (ag / ap))), 1)

def _calcular_ema_serie(vals: list, periodo: int) -> list:
    if not vals:
        return []
    k = 2.0 / (periodo + 1.0)
    emas = [vals[0]]
    for v in vals[1:]:
        emas.append(v * k + emas[-1] * (1.0 - k))
    return emas

def evaluar_gatillo_cruce_15m(k15: list) -> dict:
    if len(k15) < 102:
        return {
            "gatillo_15m": False,
            "acomodo_parcial_15m": False,
            "macd_alcista_15m": False,
            "spread_ma_pct": 9.99,
            "vol_ratio_15m": 1.0,
            "ruptura_15m_pct": 0.0,
            "motivo_15m": "Historial 15m corto",
        }

    closes = [float(x[4]) for x in k15]
    highs = [float(x[2]) for x in k15]
    vols = [float(x[5]) for x in k15]

    ma7_now = sum(closes[-7:]) / 7.0
    ma7_prev = sum(closes[-8:-1]) / 7.0
    ma25_now = sum(closes[-25:]) / 25.0
    ma99_now = sum(closes[-99:]) / 99.0

    ma7_p2 = sum(closes[-9:-2]) / 7.0
    ma25_p2 = sum(closes[-27:-2]) / 25.0
    ma99_p2 = sum(closes[-101:-2]) / 99.0
    spread_prev_pct = ((max(ma7_p2, ma25_p2, ma99_p2) - min(ma7_p2, ma25_p2, ma99_p2)) / ma99_p2 * 100.0) if ma99_p2 > 0 else 99.0

    ema12 = _calcular_ema_serie(closes, 12)
    ema26 = _calcular_ema_serie(closes, 26)
    dif_serie = [a - b for a, b in zip(ema12, ema26)]
    dea_serie = _calcular_ema_serie(dif_serie, 9)
    hist_serie = [d - s for d, s in zip(dif_serie, dea_serie)]

    dif_now = dif_serie[-1]
    dea_now = dea_serie[-1]
    hist_now = hist_serie[-1]
    hist_prev = hist_serie[-2]

    vol_now = vols[-1]
    vol_ma5 = sum(vols[-6:-1]) / 5.0 if len(vols) >= 6 else vol_now
    vol_ratio_15m = round(vol_now / vol_ma5, 3) if vol_ma5 > 0 else 1.0
    vol_txt = _formatear_ratio_vol(vol_ratio_15m)

    techo_12v = max(highs[-14:-2])
    precio_now = closes[-1]
    ruptura_pct = round(((precio_now - techo_12v) / techo_12v) * 100.0, 2) if techo_12v > 0 else 0.0

    cond_nudo = spread_prev_pct <= 2.20
    cond_ma = (ma7_now > ma25_now) and (ma7_now > ma99_now) and (ma7_now > ma7_prev)
    cond_macd = (dif_now > dea_now) and (hist_now > 0) and (hist_now > hist_prev)
    cond_vol_rupt = (vol_ratio_15m >= 1.35) and (0.05 <= ruptura_pct <= 4.50)

    puntos = int(cond_nudo) + int(cond_ma) + int(cond_macd) + int(cond_vol_rupt)
    gatillo_ok = cond_nudo and cond_ma and cond_macd and cond_vol_rupt

    if gatillo_ok:
        motivo = f"⚡ GATILLO 15M (Nudo {spread_prev_pct:.2f}% + MA7>25>99 + MACD↑ + Vol {vol_txt})"
    elif cond_ma and cond_macd:
        motivo = f"🔄 ACOMODO MA+MACD 15M (Spread {spread_prev_pct:.2f}% | Vol {vol_txt})"
    else:
        motivo = f"En espera 15m (Spread {spread_prev_pct:.2f}% | Vol {vol_txt})"

    return {
        "gatillo_15m": gatillo_ok,
        "acomodo_parcial_15m": bool(cond_ma and cond_macd),
        "macd_alcista_15m": bool(cond_macd),
        "puntos_15m": puntos,
        "spread_ma_pct": round(spread_prev_pct, 2),
        "vol_ratio_15m": vol_ratio_15m,
        "ruptura_15m_pct": ruptura_pct,
        "motivo_15m": motivo,
    }

def analizar_tecnico_pre_explosion(session: requests.Session, symbol: str) -> dict:
    if symbol in _CACHE_TECNICO:
        return dict(_CACHE_TECNICO[symbol])

    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r1d = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1d", "limit": 90}, timeout=8)
            if r1d.status_code == 429:
                time.sleep(0.4)
                continue
            r1h = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1h", "limit": 25}, timeout=8)
            r15 = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "15m", "limit": 110}, timeout=8)
            rob = session.get(f"{base_url}/api/v3/depth", params={"symbol": symbol, "limit": 20}, timeout=7)

            if r1d.status_code == 200 and r1h.status_code == 200 and r15.status_code == 200:
                k1d, k1h, k15 = r1d.json(), r1h.json(), r15.json()
                if len(k1d) < 15 or len(k1h) < 15:
                    continue

                c1d = [float(x[4]) for x in k1d]
                l1d = [float(x[3]) for x in k1d]
                h1d = [float(x[2]) for x in k1d]
                p_act = c1d[-1]
                lo, hi = min(l1d), max(h1d)
                pos_rango = round(((p_act - lo) / (hi - lo)) * 100, 1) if (hi - lo) > 0 else 50.0
                caida_3d = round(((c1d[-1] - c1d[-4]) / c1d[-4]) * 100, 2) if len(c1d) >= 4 and c1d[-4] > 0 else 0.0

                c1h = [float(x[4]) for x in k1h]
                o1h, cl1h = float(k1h[-1][1]), c1h[-1]
                o15, cl15 = float(k15[-1][1]), float(k15[-1][4])
                var_1h = round(((cl1h - o1h) / o1h) * 100, 2) if o1h > 0 else 0.0
                var_15m = round(((cl15 - o15) / o15) * 100, 2) if o15 > 0 else 0.0
                rsi_1h = calcular_rsi(c1h, 14)

                v_rec = sum(float(x[7]) for x in k1h[-2:]) / 2.0
                v_prev = sum(float(x[7]) for x in k1h[-12:-2]) / 10.0 if len(k1h) >= 12 else v_rec
                vol_surge = round(v_rec / v_prev, 2) if v_prev > 0 else 1.0

                ob_ratio_live = 1.0
                if rob.status_code == 200:
                    ob_json = rob.json()
                    bids_usd = sum(float(b[0]) * float(b[1]) for b in ob_json.get("bids", []))
                    asks_usd = sum(float(a[0]) * float(a[1]) for a in ob_json.get("asks", []))
                    if asks_usd > 0:
                        ob_ratio_live = round(min(5.0, bids_usd / asks_usd), 2)

                gatillo_info = evaluar_gatillo_cruce_15m(k15)

                if caida_3d <= -12.0:
                    est_1d = "Caída Libre 1d"
                elif pos_rango <= 35:
                    est_1d = "Suelo / Base 1d"
                elif pos_rango <= 65:
                    est_1d = "Recuperación 1d"
                else:
                    est_1d = "Tramo Alto 1d"

                score = 30
                if gatillo_info.get("gatillo_15m"):
                    score += 24
                elif gatillo_info.get("acomodo_parcial_15m"):
                    score += 12
                if vol_surge >= 1.6:
                    score += 16
                elif vol_surge >= 1.2:
                    score += 10
                if ob_ratio_live >= 1.40:
                    score += 12
                elif ob_ratio_live >= 1.15:
                    score += 7
                if 33.0 <= rsi_1h <= 66.0:
                    score += 10
                if var_1h > 0 and var_15m >= 0:
                    score += 8
                if est_1d in ("Suelo / Base 1d", "Recuperación 1d"):
                    score += 8
                if est_1d == "Caída Libre 1d":
                    score -= 35

                out = {
                    "ok": True,
                    "score_tecnico": max(10, min(99, score)),
                    "var_1h": var_1h,
                    "var_15m": var_15m,
                    "rsi_1h": rsi_1h,
                    "vol_surge": vol_surge,
                    "ob_ratio_live": ob_ratio_live,
                    "pos_rango_1d": pos_rango,
                    "estructura_1d": est_1d,
                    **gatillo_info,
                }
                _CACHE_TECNICO[symbol] = out
                return dict(out)
        except Exception:
            continue
    return {
        "ok": False,
        "score_tecnico": 0,
        "gatillo_15m": False,
        "acomodo_parcial_15m": False,
        "macd_alcista_15m": False,
        "spread_ma_pct": 9.99,
        "vol_ratio_15m": 1.0,
        "motivo_15m": "",
    }

# ==============================================================================
# 4. PUENTE UNIFICADO (CAZADOR + GANADORAS DIARIAS + JSONs + EXCEL V2)
# ==============================================================================
def _leer_hoja_limpia(path: str, sheet: str) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    hdr_idx = None
    for idx in range(min(12, len(raw))):
        vals = [str(v).strip().upper() for v in raw.iloc[idx] if pd.notna(v)]
        if any(v in ("MONEDA", "TICKER", "SYMBOL", "BLOQUE", "SETUP", "ID", "RANK") for v in vals):
            hdr_idx = idx
            break
    if hdr_idx is None:
        return pd.read_excel(path, sheet_name=sheet)
    cols = [
        str(v).strip() if pd.notna(v) and str(v).strip() != "" else f"Col_{i}"
        for i, v in enumerate(raw.iloc[hdr_idx])
    ]
    df = raw.iloc[hdr_idx + 1:].copy()
    df.columns = cols
    return df.dropna(how="all").reset_index(drop=True)

def _normalizar_etapa_e1(raw_etapa: str, prob_ia: float) -> str:
    s = str(raw_etapa or "").upper()
    if "ROJ" in s or prob_ia >= UMBRAL_GRADUACION_E1:
        return "ROJO"
    if "AMARILL" in s or prob_ia >= 78.0:
        return "AMARILLO"
    return "VERDE"

def _upsert_puente(puente: dict, sym: str, base: str, **kwargs) -> None:
    prob_v = _normalizar_pct_100(kwargs.get("prob_ia_e1"), 75.0)
    et_norm = _normalizar_etapa_e1(kwargs.get("etapa_e1"), prob_v)
    p_ref = _a_float_seguro(kwargs.get("precio_e1"), 0.0)
    p_act_e1 = _a_float_seguro(kwargs.get("precio_actual_e1"), 0.0)
    if p_ref > MAX_PRECIO_SPOT_USD:
        return
    ob_v = _a_float_seguro(kwargs.get("ob_ratio_e1"), 1.15)
    fib_v = _a_float_seguro(kwargs.get("fib_e1"), 0.50)
    rep_v = max(1, _a_int_seguro(kwargs.get("rep_e1"), 1))
    wins_v = max(0, _a_int_seguro(kwargs.get("wins_e1"), 0))
    wins_mes_v = max(0, _a_int_seguro(kwargs.get("wins_mes_actual"), 0))
    grad_flag = bool(kwargs.get("graduada_90") or prob_v >= UMBRAL_GRADUACION_E1)
    en_activo = bool(kwargs.get("en_radar_activo_e1", False))
    en_caz = bool(kwargs.get("en_cazador", False))
    prio_e2 = bool(kwargs.get("prioridad_etapa2_hoy", False))
    f_e1 = str(kwargs.get("fecha_e1") or "")[:10]

    if sym not in puente:
        puente[sym] = {
            "symbol": sym,
            "ticker": base,
            "etapa_e1": et_norm,
            "prob_ia_e1": prob_v,
            "precio_e1": p_ref,
            "precio_actual_e1": p_act_e1,
            "estructura_1d_e1": str(kwargs.get("estructura_1d_e1") or "Suelo / Base 1d").strip(),
            "ventana_e1": str(kwargs.get("ventana_e1") or "2-4 días").strip(),
            "dictamen_e1": str(kwargs.get("dictamen_e1") or "").strip(),
            "accion_e1": str(kwargs.get("accion_e1") or "").strip(),
            "ob_ratio_e1": ob_v,
            "fib_e1": fib_v,
            "rep_e1": rep_v,
            "rep_hist_e1": rep_v,
            "wins_hist_e1": wins_v,
            "wins_mes_actual": wins_mes_v,
            "fecha_e1": f_e1,
            "fecha_primera_e1": f_e1,
            "en_radar_activo_e1": en_activo,
            "en_cazador": en_caz,
            "graduada_90": grad_flag,
            "prioridad_etapa2_hoy": prio_e2,
        }
    else:
        it = puente[sym]
        if et_norm == "ROJO" or (et_norm == "AMARILLO" and it["etapa_e1"] == "VERDE"):
            it["etapa_e1"] = et_norm
        it["prob_ia_e1"] = max(it["prob_ia_e1"], prob_v)
        it["ob_ratio_e1"] = max(it["ob_ratio_e1"], ob_v)
        it["rep_e1"] = max(it["rep_e1"], rep_v)
        it["rep_hist_e1"] = max(it.get("rep_hist_e1", 1), rep_v)
        it["wins_hist_e1"] = max(it.get("wins_hist_e1", 0), wins_v)
        it["wins_mes_actual"] = max(it.get("wins_mes_actual", 0), wins_mes_v)
        if en_activo:
            it["en_radar_activo_e1"] = True
        if en_caz:
            it["en_cazador"] = True
        if grad_flag:
            it["graduada_90"] = True
        if prio_e2:
            it["prioridad_etapa2_hoy"] = True
        if p_ref > 0 and it["precio_e1"] <= 0:
            it["precio_e1"] = p_ref
        if p_act_e1 > 0:
            it["precio_actual_e1"] = p_act_e1
        if f_e1 and (not it["fecha_primera_e1"] or f_e1 < it["fecha_primera_e1"]):
            it["fecha_primera_e1"] = f_e1
        if kwargs.get("dictamen_e1") and not it["dictamen_e1"]:
            it["dictamen_e1"] = str(kwargs.get("dictamen_e1")).strip()

def cargar_puente_cazador_tactico(fecha_hoy: str) -> tuple:
    puente = {}
    cazador_unificado_rows = []
    cazador_leido_ok = False

    gan_files = sorted(glob.glob("AUDITORIA_VERDE_GANADORAS*.xlsx"), key=lambda p: -os.path.getmtime(p))
    for ruta_g in gan_files[:1]:
        try:
            xls_g = pd.ExcelFile(ruta_g)
            hojas_g = set(xls_g.sheet_names)
            if "ASISTENTE_IA_GANADORAS" in hojas_g:
                df_ag = _leer_hoja_limpia(ruta_g, "ASISTENTE_IA_GANADORAS")
                for _, row in df_ag.iterrows():
                    sym, base = _normalizar_sym_base(row.get("MONEDA"))
                    if not sym:
                        continue
                    v_mes = _a_int_seguro(row.get("VECES MES"), 1)
                    p_act_g = _a_float_seguro(row.get("ACTUAL $"), 0.0)
                    _upsert_puente(
                        puente, sym, base,
                        etapa_e1="ROJO" if v_mes >= 2 else "AMARILLO",
                        prob_ia_e1=92.0 if v_mes >= 2 else 84.0,
                        precio_e1=p_act_g,
                        precio_actual_e1=p_act_g,
                        dictamen_e1=str(row.get("DICTAMEN ASISTENTE IA") or "Líder reincidente de ganadoras"),
                        rep_e1=max(3, v_mes * 2),
                        wins_e1=v_mes,
                        wins_mes_actual=v_mes,
                        fecha_e1=fecha_hoy,
                        en_radar_activo_e1=True,
                        graduada_90=bool(v_mes >= 2),
                    )
            if "CRUCE_Y_PATRONES" in hojas_g:
                df_cp = _leer_hoja_limpia(ruta_g, "CRUCE_Y_PATRONES")
                for _, row in df_cp.iterrows():
                    sym, base = _normalizar_sym_base(row.get("MONEDA"))
                    if not sym:
                        continue
                    v_win = _a_int_seguro(row.get("VECES WIN"), 1)
                    p_act_cp = _a_float_seguro(row.get("$ ACTUAL"), 0.0)
                    _upsert_puente(
                        puente, sym, base,
                        etapa_e1="ROJO" if v_win >= 2 else "AMARILLO",
                        prob_ia_e1=90.0 if v_win >= 2 else 82.0,
                        precio_e1=p_act_cp,
                        precio_actual_e1=p_act_cp,
                        estructura_1d_e1=str(row.get("ESTADO ESTRUCTURA") or "Suelo / Base 1d"),
                        rep_e1=max(2, v_win * 2),
                        wins_e1=v_win,
                        wins_mes_actual=v_win,
                        fecha_e1=str(row.get("1ª WIN") or fecha_hoy)[:10],
                        en_radar_activo_e1=bool(v_win >= 2),
                        graduada_90=bool(v_win >= 2),
                    )
        except Exception as e:
            log.warning(f"No se pudo leer puente de ganadoras desde {ruta_g}: {e}")

    caz_files = sorted(glob.glob("HISTORICO_CAZADOR_TACTICO*.xlsx"), key=lambda p: -os.path.getmtime(p))
    for ruta_caz in caz_files[:1]:
        try:
            xls = pd.ExcelFile(ruta_caz)
            hojas = set(xls.sheet_names)
            if "2_RADAR_ACTIVO_IA" in hojas:
                df_act = _leer_hoja_limpia(ruta_caz, "2_RADAR_ACTIVO_IA")
                col_mon = _buscar_columna(df_act, ("MONEDA", "TICKER", "SYMBOL"))
                col_etapa = _buscar_columna(df_act, ("ETAPA ACTUAL", "ETAPA", "CATALOGACIÓN"))
                col_prob = _buscar_columna(df_act, ("BLINDAJE IA", "PROB. IA (%)", "BLINDAJE %"))
                col_accion = _buscar_columna(df_act, ("ACCIÓN / PRIORIDAD", "ACCIÓN MATRIZ", "ACCIÓN"))
                col_dict = _buscar_columna(df_act, ("DICTAMEN IA", "DICTAMEN ASISTENTE IA"))
                col_p_ini = _buscar_columna(df_act, ("PRECIO INICIO", "PRECIO INICIAL ($)"))
                col_p_act = _buscar_columna(df_act, ("PRECIO ACTUAL",))
                col_est1d = _buscar_columna(df_act, ("ESTRUCTURA 1D",))
                col_fib = _buscar_columna(df_act, ("FIBONACCI 4H", "FIBONACCI"))

                if col_mon:
                    for _, row in df_act.iterrows():
                        sym, base = _normalizar_sym_base(row.get(col_mon))
                        if not sym:
                            continue
                        prob_raw = _normalizar_pct_100(row.get(col_prob) if col_prob else None, 75.0)
                        dictamen = str(row.get(col_dict) or "").strip() if col_dict else ""
                        accion = str(row.get(col_accion) or "").strip() if col_accion else ""
                        es_prio_e2 = ("PRIORIDAD_ETAPA_2" in accion.upper()) or ("APROBADA_A_PRE_EXPLOSION" in accion.upper())
                        ob_col = _a_float_seguro(row.get("OB RATIO"), 0.0) if "OB RATIO" in df_act.columns else 0.0
                        m_ob = re.search(r"OB[:\s]*([0-9]+(?:\.[0-9]+)?)x", dictamen, re.IGNORECASE)
                        ob_ratio = ob_col if ob_col > 0 else (float(m_ob.group(1)) if m_ob else 1.15)
                        m_rep = re.search(r"Rep\s*(\d+)", dictamen, re.IGNORECASE)
                        rep_e1 = int(m_rep.group(1)) if m_rep else 1
                        fib_raw = str(row.get(col_fib) or "") if col_fib else ""
                        m_fib = re.search(r"([0-9]+\.[0-9]+)", fib_raw or dictamen)
                        fib_val = float(m_fib.group(1)) if m_fib else 0.50

                        p_ini_e1 = _a_float_seguro(row.get(col_p_ini) if col_p_ini else 0.0, 0.0)
                        p_act_e1 = _a_float_seguro(row.get(col_p_act) if col_p_act else 0.0, 0.0)

                        _upsert_puente(
                            puente, sym, base,
                            etapa_e1=row.get(col_etapa) if col_etapa else "VERDE",
                            prob_ia_e1=prob_raw,
                            precio_e1=p_ini_e1,
                            precio_actual_e1=p_act_e1,
                            estructura_1d_e1=(row.get(col_est1d) if col_est1d else None) or "Suelo / Base 1d",
                            ventana_e1=row.get("VENTANA SIMILITUD") or "2-4 días",
                            dictamen_e1=dictamen,
                            accion_e1=accion,
                            ob_ratio_e1=ob_ratio,
                            fib_e1=fib_val,
                            rep_e1=rep_e1,
                            fecha_e1=fecha_hoy,
                            en_radar_activo_e1=True,
                            en_cazador=True,
                            graduada_90=bool(prob_raw >= UMBRAL_GRADUACION_E1 or "GRADUADA" in accion.upper() or es_prio_e2),
                            prioridad_etapa2_hoy=es_prio_e2,
                        )

            if "7_SEGUIMIENTO_GRADUADAS_30D" in hojas:
                df_g30 = _leer_hoja_limpia(ruta_caz, "7_SEGUIMIENTO_GRADUADAS_30D")
                for _, row in df_g30.iterrows():
                    sym, base = _normalizar_sym_base(row.get("Moneda"))
                    if not sym:
                        continue
                    prob_g = _normalizar_pct_100(row.get("Prob. IA (%)"), 92.0)
                    p_grad = _a_float_seguro(row.get("Precio Graduación ($)"), 0.0)
                    f_grad = str(row.get("Fecha Graduación (>=90%)") or fecha_hoy)[:10]
                    _upsert_puente(
                        puente, sym, base,
                        etapa_e1="ROJO",
                        prob_ia_e1=prob_g,
                        precio_e1=p_grad,
                        precio_actual_e1=p_grad,
                        dictamen_e1=str(row.get("Estado Objetivo (Seguimiento 30d)") or "Graduada >=90% Cazador"),
                        accion_e1="GRADUADA_ETAPA_2",
                        fecha_e1=f_grad,
                        en_radar_activo_e1=(f_grad >= fecha_hoy),
                        en_cazador=True,
                        graduada_90=True,
                    )

            if "3_REGISTRO_MAESTRO" in hojas:
                df_reg = _leer_hoja_limpia(ruta_caz, "3_REGISTRO_MAESTRO")
                col_mon_r = _buscar_columna(df_reg, ("Moneda", "Ticker", "Symbol"))
                col_fec_r = _buscar_columna(df_reg, ("Fecha",))
                col_cat_r = _buscar_columna(df_reg, ("Catalogación", "Etapa"))
                col_eta_r = _buscar_columna(df_reg, ("Etapa / Blindaje", "Prob. IA (%)", "Blindaje (%)"))
                col_pin_r = _buscar_columna(df_reg, ("Precio Inicial ($)",))
                col_e1d_r = _buscar_columna(df_reg, ("Estructura 1D",))
                col_ent_r = _buscar_columna(df_reg, ("Entrega a Pre-Explosión (Ley 1)", "Entrega Pre-Explosión"))
                col_res_r = _buscar_columna(df_reg, ("Resultado Auditado",))
                col_mot_r = _buscar_columna(df_reg, ("Motivo / Diagnóstico 6 Leyes", "Diagnóstico 6 Leyes"))
                col_ven_r = _buscar_columna(df_reg, ("Ventana Tiempo Subida (Similitud)",))
                col_fib_r = _buscar_columna(df_reg, ("Fibonacci",))

                if col_mon_r:
                    cazador_leido_ok = True
                    if col_fec_r:
                        df_reg["_dt_sort"] = pd.to_datetime(df_reg[col_fec_r], errors="coerce")
                        df_reg = df_reg.sort_values("_dt_sort", kind="mergesort").reset_index(drop=True)
                    df_reg["base_clean"] = df_reg[col_mon_r].astype(str).str.strip().str.upper()

                    for base, grp in df_reg.groupby("base_clean"):
                        sym, b_ok = _normalizar_sym_base(base)
                        if not sym:
                            continue
                        wins_8 = int(grp[col_res_r].astype(str).str.contains("REBOTE_EXITOSO|GANADORA", na=False).sum()) if col_res_r else 0
                        ult_f = grp.iloc[-1]
                        prim_f = grp.iloc[0]
                        p_ult = _a_float_seguro(ult_f.get(col_pin_r) if col_pin_r else 0.0, 0.0)
                        p_ref = _a_float_seguro(prim_f.get(col_pin_r) if col_pin_r else 0.0, 0.0) or p_ult
                        prob_hist = _normalizar_pct_100(ult_f.get(col_eta_r) if col_eta_r else 75.0, 75.0)
                        entrega_txt = str(ult_f.get(col_ent_r) or "").upper() if col_ent_r else ""
                        f_ult_str = str(ult_f.get(col_fec_r) or fecha_hoy)[:10] if col_fec_r else fecha_hoy
                        f_prim_str = str(prim_f.get(col_fec_r) or fecha_hoy)[:10] if col_fec_r else fecha_hoy
                        es_bloqueada_o_retenida = ("DESCARTADA" in entrega_txt) or ("RETENER" in entrega_txt)
                        es_aprobada_hoy = ("APROBADA" in entrega_txt) and (not es_bloqueada_o_retenida) and (f_ult_str == fecha_hoy)
                        _upsert_puente(
                            puente, sym, b_ok,
                            etapa_e1=(ult_f.get(col_cat_r) if col_cat_r else None) or "VERDE",
                            prob_ia_e1=91.0 if es_aprobada_hoy and prob_hist < 90.0 else prob_hist,
                            precio_e1=p_ref,
                            precio_actual_e1=p_ult,
                            estructura_1d_e1=(ult_f.get(col_e1d_r) if col_e1d_r else None) or "Suelo / Base 1d",
                            ventana_e1=(ult_f.get(col_ven_r) if col_ven_r else None) or "2-4 días",
                            dictamen_e1=(ult_f.get(col_mot_r) if col_mot_r else "") or "",
                            accion_e1=entrega_txt,
                            fib_e1=_a_float_seguro(ult_f.get(col_fib_r) if col_fib_r else 0.5, 0.5),
                            rep_e1=int(len(grp)),
                            wins_e1=wins_8,
                            fecha_e1=f_ult_str if es_aprobada_hoy else f_prim_str,
                            en_radar_activo_e1=es_aprobada_hoy and (not es_bloqueada_o_retenida),
                            en_cazador=True,
                            graduada_90=bool(es_aprobada_hoy or prob_hist >= UMBRAL_GRADUACION_E1),
                        )

                    for _, r_row in df_reg.iterrows():
                        s_u, b_u = _normalizar_sym_base(r_row.get(col_mon_r))
                        if not s_u:
                            continue
                        cat_u = str(r_row.get(col_cat_r) or "VERDE").strip().upper() if col_cat_r else "VERDE"
                        ent_u = str(r_row.get(col_ent_r) or "").strip() if col_ent_r else ""
                        if not ent_u or ent_u.upper() == "NAN":
                            ent_u = "APROBADA_A_PRE_EXPLOSION" if "VERD" in cat_u else "EVALUADA_EN_CAZADOR"
                        cazador_unificado_rows.append({
                            "Fecha": str(r_row.get(col_fec_r) or fecha_hoy)[:10] if col_fec_r else fecha_hoy,
                            "Moneda": b_u,
                            "Catalogación": cat_u,
                            "Prob. IA (%)": _normalizar_pct_100(r_row.get(col_eta_r) if col_eta_r else 75.0, 75.0),
                            "Precio Inicial ($)": _a_float_seguro(r_row.get(col_pin_r) if col_pin_r else 0.0, 0.0),
                            "Estructura 1D": str(r_row.get(col_e1d_r) or "Suelo / Base 1d") if col_e1d_r else "Suelo / Base 1d",
                            "Entrega Pre-Explosión": ent_u,
                            "Resultado Auditado": str(r_row.get(col_res_r) or "PENDIENTE") if col_res_r else "PENDIENTE",
                            "Diagnóstico 6 Leyes": str(r_row.get(col_mot_r) or "") if col_mot_r else "",
                        })
        except Exception as e:
            log.warning(f"No se pudo leer puente externo desde {ruta_caz}: {e}")

    if os.path.exists(EXCEL_PRE_FILE):
        try:
            xls_v2 = pd.ExcelFile(EXCEL_PRE_FILE)
            hojas_v2 = set(xls_v2.sheet_names)

            if "2_RADAR_ACTIVO_IA" in hojas_v2:
                df_r2 = _leer_hoja_limpia(EXCEL_PRE_FILE, "2_RADAR_ACTIVO_IA")
                for _, row in df_r2.iterrows():
                    sym, base = _normalizar_sym_base(row.get("MONEDA"))
                    if not sym:
                        continue
                    prob_b = _normalizar_pct_100(row.get("BLINDAJE") or row.get("PROB. IA (%)"), 80.0)
                    cert_s = str(row.get("CERTIFICADA") or "").upper()
                    _upsert_puente(
                        puente, sym, base,
                        etapa_e1=row.get("SEMÁFORO") or row.get("ETAPA") or "VERDE",
                        prob_ia_e1=prob_b,
                        precio_e1=_a_float_seguro(row.get("PRECIO"), 0.0),
                        estructura_1d_e1=row.get("FIBONACCI") or "Suelo / Base 1d",
                        ventana_e1=row.get("MADURACIÓN") or "2.0d",
                        dictamen_e1=row.get("DICTAMEN IA") or "",
                        accion_e1=row.get("ACCIÓN") or "",
                        ob_ratio_e1=_a_float_seguro(row.get("BIDS/ASKS"), 1.15),
                        fecha_e1=fecha_hoy,
                        en_radar_activo_e1=True,
                        en_cazador=True,
                        graduada_90=bool("SÍ" in cert_s or prob_b >= UMBRAL_GRADUACION_E1),
                    )

            if not cazador_leido_ok and "11_CAZADOR_TACTICO_UNIFICADO" in hojas_v2:
                df_c11 = _leer_hoja_limpia(EXCEL_PRE_FILE, "11_CAZADOR_TACTICO_UNIFICADO")
                col_m11 = _buscar_columna(df_c11, ("Moneda", "Ticker", "Symbol"))
                if col_m11:
                    df_c11["base_c"] = df_c11[col_m11].astype(str).str.strip().str.upper()
                    for base, grp in df_c11.groupby("base_c"):
                        sym, b_ok = _normalizar_sym_base(base)
                        if not sym:
                            continue
                        wins_11 = int(grp["Resultado Auditado"].astype(str).str.contains("GANADORA|REBOTE", na=False).sum()) if "Resultado Auditado" in grp.columns else 0
                        ult = grp.iloc[-1]
                        prim = grp.iloc[0]
                        _upsert_puente(
                            puente, sym, b_ok,
                            etapa_e1=ult.get("Catalogación") or "VERDE",
                            prob_ia_e1=85.0,
                            precio_e1=_a_float_seguro(ult.get("Precio Inicial ($)"), 0.0) or _a_float_seguro(prim.get("Precio Inicial ($)"), 0.0),
                            estructura_1d_e1=ult.get("Estructura 1D") or "Suelo / Base 1d",
                            dictamen_e1=ult.get("Diagnóstico 6 Leyes") or "",
                            rep_e1=int(len(grp)),
                            wins_e1=wins_11,
                            fecha_e1=str(ult.get("Fecha") or fecha_hoy)[:10],
                            en_radar_activo_e1=False,
                            en_cazador=True,
                        )
                    for _, r_row in df_c11.iterrows():
                        s_u, b_u = _normalizar_sym_base(r_row.get(col_m11))
                        if not s_u:
                            continue
                        cazador_unificado_rows.append({
                            "Fecha": str(r_row.get("Fecha") or fecha_hoy)[:10],
                            "Moneda": b_u,
                            "Catalogación": str(r_row.get("Catalogación") or "VERDE"),
                            "Prob. IA (%)": _normalizar_pct_100(r_row.get("Prob. IA (%)"), 85.0),
                            "Precio Inicial ($)": _a_float_seguro(r_row.get("Precio Inicial ($)"), 0.0),
                            "Estructura 1D": str(r_row.get("Estructura 1D") or "Suelo / Base 1d"),
                            "Entrega Pre-Explosión": str(r_row.get("Entrega Pre-Explosión") or "SEGUIMIENTO"),
                            "Resultado Auditado": str(r_row.get("Resultado Auditado") or "PENDIENTE"),
                            "Diagnóstico 6 Leyes": str(r_row.get("Diagnóstico 6 Leyes") or ""),
                        })

            if "3_REGISTRO_MAESTRO" in hojas_v2:
                df_m3 = _leer_hoja_limpia(EXCEL_PRE_FILE, "3_REGISTRO_MAESTRO")
                col_m3 = _buscar_columna(df_m3, ("Moneda", "Ticker", "Symbol"))
                if col_m3:
                    df_m3["base_m"] = df_m3[col_m3].astype(str).str.strip().str.upper()
                    for base, grp in df_m3.groupby("base_m"):
                        sym, b_ok = _normalizar_sym_base(base)
                        if not sym:
                            continue
                        wins_3 = int(grp["Estado"].astype(str).str.contains("GANADORA", na=False).sum()) if "Estado" in grp.columns else 0
                        ult = grp.iloc[-1]
                        prim = grp.iloc[0]
                        ia_v = _normalizar_pct_100(ult.get("IA %"), 78.0)
                        confl = "CAZADOR" in str(ult.get("Confluencia") or ult.get("Origen") or "").upper()
                        _upsert_puente(
                            puente, sym, b_ok,
                            etapa_e1=ult.get("Semáforo Máx") or ult.get("Semáforo Ini") or "VERDE",
                            prob_ia_e1=ia_v,
                            precio_e1=_a_float_seguro(ult.get("$ Actual/Win"), 0.0) or _a_float_seguro(ult.get("$ Entrada"), 0.0) or _a_float_seguro(prim.get("$ Entrada"), 0.0),
                            ob_ratio_e1=_a_float_seguro(ult.get("Bids/Asks"), 1.15),
                            fib_e1=_a_float_seguro(ult.get("Fib"), 0.50),
                            rep_e1=int(len(grp)),
                            wins_e1=wins_3,
                            fecha_e1=str(ult.get("Fecha") or prim.get("Fecha") or fecha_hoy)[:10],
                            en_radar_activo_e1=(str(ult.get("Estado") or "").upper() in ("ACTIVA", "PENDIENTE")),
                            en_cazador=confl,
                        )

            if "6_TRAZABILIDAD_Y_PATRONES" in hojas_v2:
                df_t6 = _leer_hoja_limpia(EXCEL_PRE_FILE, "6_TRAZABILIDAD_Y_PATRONES")
                col_m6 = _buscar_columna(df_t6, ("Moneda", "Ticker", "Symbol"))
                if col_m6:
                    for _, row in df_t6.iterrows():
                        sym, b_ok = _normalizar_sym_base(row.get(col_m6))
                        if not sym:
                            continue
                        _upsert_puente(
                            puente, sym, b_ok,
                            etapa_e1=row.get("Color Actual") or row.get("Color Ini") or "VERDE",
                            prob_ia_e1=_normalizar_pct_100(row.get("Prob. Rebote %"), 75.0),
                            precio_e1=0.0,
                            estructura_1d_e1=row.get("Estructura Actual") or "Suelo / Base 1d",
                            rep_e1=_a_int_seguro(row.get("Apariciones"), 1),
                            fecha_e1=str(row.get("Última Fecha") or row.get("1ª Fecha") or fecha_hoy)[:10],
                            en_radar_activo_e1=False,
                        )
        except Exception as e:
            log.warning(f"No se pudo leer puente interno desde {EXCEL_PRE_FILE}: {e}")

    if os.path.exists(HISTORIAL_PERLAS_FILE):
        try:
            with open(HISTORIAL_PERLAS_FILE, "r", encoding="utf-8") as f:
                dp = json.load(f)
            if isinstance(dp, dict):
                for clave_p in ("graduadas", "graduadas_pre_explosion", "activas", "posta"):
                    bloque = dp.get(clave_p)
                    if not isinstance(bloque, dict):
                        continue
                    es_bloque_grad = clave_p in ("graduadas", "graduadas_pre_explosion")
                    for k, info in bloque.items():
                        if not isinstance(info, dict):
                            continue
                        sym, base = _normalizar_sym_base(info.get("symbol") or info.get("moneda") or info.get("base") or k)
                        if not sym:
                            continue
                        prob_v = _normalizar_pct_100(
                            info.get("prob_ia") or info.get("blindaje_pct") or info.get("prob_conv_est"),
                            75.0,
                        )
                        p_ref = _a_float_seguro(
                            info.get("precio_inicio") or info.get("precio_det") or info.get("precio_ref") or info.get("precio_entrada") or info.get("precio_inicial"),
                            0.0,
                        )
                        p_act_p = _a_float_seguro(info.get("precio_actual") or info.get("precio"), 0.0)
                        _upsert_puente(
                            puente, sym, base,
                            etapa_e1=info.get("etapa") or info.get("catalogacion") or info.get("fase") or info.get("semaforo"),
                            prob_ia_e1=prob_v,
                            precio_e1=p_ref,
                            precio_actual_e1=p_act_p,
                            estructura_1d_e1=info.get("estructura_1d") or "Suelo / Base 1d",
                            ventana_e1=info.get("ventana") or info.get("ventana_tiempo_est") or "2-4 días",
                            dictamen_e1=info.get("dictamen") or info.get("motivo") or "Graduada desde Cazador Táctico",
                            accion_e1="GRADUADA_ETAPA_2" if es_bloque_grad else "SEGUIMIENTO_E1",
                            ob_ratio_e1=_a_float_seguro(info.get("ob_ratio"), 1.15),
                            fib_e1=_a_float_seguro(info.get("fib_30d") or info.get("fibonacci"), 0.5),
                            rep_e1=_a_int_seguro(info.get("recurrencia_cazador") or info.get("apariciones") or info.get("veces"), 1),
                            fecha_e1=str(info.get("fecha_grad") or info.get("fecha_graduacion") or info.get("fecha_iso") or info.get("fecha") or fecha_hoy)[:10],
                            en_radar_activo_e1=True,
                            en_cazador=True,
                            graduada_90=bool(es_bloque_grad or info.get("graduada") or prob_v >= UMBRAL_GRADUACION_E1),
                        )
        except Exception as e:
            log.warning(f"Error leyendo {HISTORIAL_PERLAS_FILE}: {e}")

    if os.path.exists(REPORTE_IA_TACTICO_FILE):
        try:
            with open(REPORTE_IA_TACTICO_FILE, "r", encoding="utf-8") as f:
                rt = json.load(f)
            if isinstance(rt, dict):
                for lista_k in ("prioridad_etapa2", "seguimiento_semanal"):
                    es_prio = lista_k == "prioridad_etapa2"
                    for it in rt.get(lista_k) or []:
                        if not isinstance(it, dict):
                            continue
                        sym, base = _normalizar_sym_base(it.get("symbol") or it.get("moneda") or it.get("base"))
                        if not sym:
                            continue
                        prob_v = _normalizar_pct_100(it.get("prob_ia") or it.get("blindaje_pct"), 85.0)
                        p_ini_rt = _a_float_seguro(it.get("precio_inicio") or it.get("precio_entrada"), 0.0)
                        p_act_rt = _a_float_seguro(it.get("precio_actual") or it.get("precio"), 0.0)
                        _upsert_puente(
                            puente, sym, base,
                            etapa_e1=it.get("etapa") or it.get("catalogacion"),
                            prob_ia_e1=prob_v,
                            precio_e1=p_ini_rt,
                            precio_actual_e1=p_act_rt,
                            estructura_1d_e1=it.get("estructura_1d") or "Suelo / Base 1d",
                            ventana_e1=it.get("ventana") or it.get("ventana_tiempo_est") or "2-4 días",
                            dictamen_e1=it.get("dictamen") or "",
                            accion_e1="GRADUADA_ETAPA_2" if es_prio else "SEGUIMIENTO_E1",
                            ob_ratio_e1=_a_float_seguro(it.get("ob_ratio"), 1.15),
                            fib_e1=_a_float_seguro(it.get("fib_30d") or it.get("fibonacci"), 0.5),
                            rep_e1=_a_int_seguro(it.get("recurrencia") or it.get("apariciones"), 1),
                            fecha_e1=fecha_hoy,
                            en_radar_activo_e1=True,
                            en_cazador=True,
                            graduada_90=bool(es_prio or it.get("graduada") or prob_v >= UMBRAL_GRADUACION_E1),
                            prioridad_etapa2_hoy=es_prio,
                        )
        except Exception as e:
            log.warning(f"Error leyendo {REPORTE_IA_TACTICO_FILE}: {e}")

    log.info(f"Puente Unificado V8.6 cargado: {len(puente)} monedas únicas consolidadas ({len(cazador_unificado_rows)} filas Cazador).")
    return puente, cazador_unificado_rows

def cargar_base_excel_existente() -> dict:
    otros = sorted(
        [
            p for p in glob.glob("AUDITORIA_PRE_EXPLOSION*.xlsx")
            if os.path.abspath(p) != os.path.abspath(EXCEL_PRE_FILE)
        ],
        key=lambda p: -os.path.getmtime(p),
    )
    candidatos = ([EXCEL_PRE_FILE] if os.path.exists(EXCEL_PRE_FILE) else []) + otros

    resultado = {
        "ruta_base": EXCEL_PRE_FILE if os.path.exists(EXCEL_PRE_FILE) else (candidatos[0] if candidatos else ""),
        "trazabilidad": pd.DataFrame(),
        "ranking": pd.DataFrame(),
        "registro_maestro": pd.DataFrame(),
        "freq_por_moneda": {},
        "otros_archivos_duplicados": otros,
    }

    for ruta in candidatos:
        try:
            xls = pd.ExcelFile(ruta)
            hojas = set(xls.sheet_names)
            if resultado["trazabilidad"].empty and "6_TRAZABILIDAD_Y_PATRONES" in hojas:
                resultado["trazabilidad"] = _leer_hoja_limpia(ruta, "6_TRAZABILIDAD_Y_PATRONES")
            if resultado["ranking"].empty and "4_RANKING_MONEDAS" in hojas:
                resultado["ranking"] = _leer_hoja_limpia(ruta, "4_RANKING_MONEDAS")
            if resultado["registro_maestro"].empty and "3_REGISTRO_MAESTRO" in hojas:
                resultado["registro_maestro"] = _leer_hoja_limpia(ruta, "3_REGISTRO_MAESTRO")
        except Exception as e:
            log.warning(f"No se pudo leer '{ruta}': {e}")

    df_reg = resultado["registro_maestro"]
    freq_map = {}
    col_mon_reg = _buscar_columna(df_reg, ("Moneda", "Ticker", "Symbol"))
    col_fec_reg = _buscar_columna(df_reg, ("Fecha", "Fecha Verde", "Fecha Detección"))

    if not df_reg.empty and col_mon_reg and col_fec_reg:
        tmp = df_reg.copy()
        tmp["sym"] = tmp[col_mon_reg].astype(str).str.strip().str.upper()
        tmp["dt"] = pd.to_datetime(tmp[col_fec_reg], errors="coerce", dayfirst=False)
        tmp["mes"] = tmp["dt"].dt.strftime("%Y-%m")
        for sym, grp in tmp.groupby("sym"):
            if sym and sym != "NAN":
                freq_map[sym] = {
                    "senales_hist": int(len(grp)),
                    "oct_2026": int((grp["mes"] == "2026-10").sum()),
                    "nov_2026": int((grp["mes"] == "2026-11").sum()),
                    "dic_2026": int((grp["mes"] == "2026-12").sum()),
                }

    resultado["freq_por_moneda"] = freq_map
    return resultado

# ==============================================================================
# 5. PASOS DEL PIPELINE EN CADENA (SINCRONIZADO EXCEL <-> TELEGRAM)
# ==============================================================================
def _registrar_transicion_color(info: dict, nuevo_color: str, ts_now: str) -> None:
    color_prev = str(info.get("color_actual") or "").upper()
    nuevo_c = str(nuevo_color or "VERDE").upper()
    hist = info.get("historial_colores")
    if not isinstance(hist, list):
        hist = []
        if color_prev:
            hist.append({"color": color_prev, "ts": str(info.get("ts_verde") or ts_now)})

    if not hist or hist[-1].get("color") != nuevo_c:
        hist.append({"color": nuevo_c, "ts": ts_now})
        if nuevo_c == "AMARILLO" and not info.get("ts_amarillo"):
            info["ts_amarillo"] = ts_now
        if nuevo_c == "ROJO":
            info["ts_rojo"] = ts_now

    info["historial_colores"] = hist[-12:]
    info["color_actual"] = nuevo_c

    secuencia = [h.get("color", "") for h in info["historial_colores"]]
    iconos = {"VERDE": "🟢", "AMARILLO": "🟡", "ROJO": "🔴"}
    ruta_ico = "->".join(iconos.get(c, c) for c in secuencia if c in iconos)
    info["ruta_colores_txt"] = ruta_ico or iconos.get(nuevo_c, "🟢")
    if len(set(secuencia)) >= 2 and ("ROJO" in secuencia or "AMARILLO" in secuencia):
        info["escalo_color"] = f"🚀 SÍ ({info['ruta_colores_txt']})"

def paso_1_hidratar_registro(ctx: dict) -> dict:
    dt_art = _extraer_dt_art(ctx)
    ctx["dt_art"] = dt_art
    fecha_hoy = dt_art.strftime("%Y-%m-%d")
    ts_now = dt_art.strftime("%Y-%m-%d %H:%M")
    log.info(f"[PASO 1/6] Hidratando universo completo y líderes reincidentes ({fecha_hoy})...")

    data = {
        "ultima_actualizacion": ts_now,
        "dias": {},
        "ultimo_reporte_semanal": "",
        "registro_verdes": {},
    }
    if os.path.exists(HISTORIAL_GANADORAS_FILE):
        try:
            with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                data.update(loaded)
                if not isinstance(data.get("dias"), dict):
                    data["dias"] = {}
                if not isinstance(data.get("registro_verdes"), dict):
                    data["registro_verdes"] = {}
        except Exception as e:
            log.warning(f"Error leyendo {HISTORIAL_GANADORAS_FILE}: {e}")

    puente_caz, cazador_unificado_rows = cargar_puente_cazador_tactico(fecha_hoy)
    reg = data["registro_verdes"]
    ultimas_cazador_syms = set()

    for sym_old in list(reg.keys()):
        if not isinstance(reg[sym_old], dict):
            del reg[sym_old]
            continue
        _, b_check = _normalizar_sym_base(sym_old)
        p_old = _a_float_seguro(reg[sym_old].get("precio_verde") or reg[sym_old].get("precio_actual"), 0.0)
        if not b_check or p_old > MAX_PRECIO_SPOT_USD:
            del reg[sym_old]

    for sym, info_c in puente_caz.items():
        if info_c.get("en_radar_activo_e1") or info_c.get("prioridad_etapa2_hoy"):
            ultimas_cazador_syms.add(sym)
        base = info_c["ticker"]
        etapa_e1 = info_c.get("etapa_e1", "VERDE")
        prob_ia_e1 = _normalizar_pct_100(info_c.get("prob_ia_e1"), 75.0)
        rep_e1 = max(_a_int_seguro(info_c.get("rep_e1"), 1), _a_int_seguro(info_c.get("rep_hist_e1"), 1))
        wins_e1 = _a_int_seguro(info_c.get("wins_hist_e1"), 0)
        wins_mes_v = _a_int_seguro(info_c.get("wins_mes_actual"), 0)
        grad_90 = bool(info_c.get("graduada_90") or prob_ia_e1 >= UMBRAL_GRADUACION_E1)
        prio_e2 = bool(info_c.get("prioridad_etapa2_hoy", False))
        en_caz = bool(info_c.get("en_cazador", False))
        f_prim = fecha_hoy if prio_e2 else str(info_c.get("fecha_primera_e1") or info_c.get("fecha_e1") or fecha_hoy)[:10]

        p_nuevo_ciclo = _a_float_seguro(info_c.get("precio_actual_e1"), 0.0) or _a_float_seguro(info_c.get("precio_e1"), 0.0)

        if sym not in reg:
            reg[sym] = {
                "symbol": sym,
                "ticker": base,
                "fecha_verde": f_prim,
                "ts_verde": ts_now,
                "ts_amarillo": ts_now if (not prio_e2 and etapa_e1 in ("AMARILLO", "ROJO")) else "",
                "ts_rojo": ts_now if (not prio_e2 and etapa_e1 == "ROJO") else "",
                "precio_verde": p_nuevo_ciclo,
                "es_oro": grad_90,
                "graduada_90": grad_90,
                "prioridad_etapa2_hoy": prio_e2,
                "en_cazador": en_caz,
                "origen": "CAZADOR_TACTICO" if en_caz else "PRE_EXPLOSION",
                "estado": "PENDIENTE",
                "cumple_ley1": True,
                "recurrencia_cazador": rep_e1,
                "apariciones_total": rep_e1,
                "ganadoras_hist": wins_e1,
                "wins_mes_actual": wins_mes_v,
                "color_actual": "VERDE",
                "historial_colores": [{"color": "VERDE", "ts": ts_now}],
                "ruta_colores_txt": "🟢",
                "prob_ia_e1": prob_ia_e1,
                "ob_ratio_e1": _a_float_seguro(info_c.get("ob_ratio_e1"), 1.15),
                "fib_e1": _a_float_seguro(info_c.get("fib_e1"), 0.50),
                "ventana_tiempo_est": str(info_c.get("ventana_e1") or "2-4 días"),
                "estructura_actual": str(info_c.get("estructura_1d_e1") or "Suelo / Base 1d"),
                "dictamen_e1": str(info_c.get("dictamen_e1") or ""),
                "fecha_ganadora": "",
                "ts_ganadora": "",
                "precio_ganadora": 0.0,
                "retorno_actual_pct": 0.0,
                "max_subida_pct": 0.0,
                "subida_24h_dia_pct": 0.0,
                "dias_demora": None,
            }
            if not prio_e2 and etapa_e1 in ("AMARILLO", "ROJO"):
                _registrar_transicion_color(reg[sym], etapa_e1, ts_now)
        else:
            if en_caz:
                reg[sym]["en_cazador"] = True
                reg[sym]["origen"] = "CAZADOR_TACTICO"
            reg[sym]["prioridad_etapa2_hoy"] = prio_e2
            reg[sym]["prob_ia_e1"] = max(_normalizar_pct_100(reg[sym].get("prob_ia_e1"), 0.0), prob_ia_e1)
            reg[sym]["ob_ratio_e1"] = _a_float_seguro(info_c.get("ob_ratio_e1") or reg[sym].get("ob_ratio_e1"), 1.15)
            reg[sym]["fib_e1"] = _a_float_seguro(info_c.get("fib_e1") or reg[sym].get("fib_e1"), 0.50)
            reg[sym]["ventana_tiempo_est"] = str(info_c.get("ventana_e1") or reg[sym].get("ventana_tiempo_est") or "2-4 días")
            reg[sym]["dictamen_e1"] = str(info_c.get("dictamen_e1") or reg[sym].get("dictamen_e1") or "")
            reg[sym]["recurrencia_cazador"] = max(_a_int_seguro(reg[sym].get("recurrencia_cazador"), 1), rep_e1)
            reg[sym]["apariciones_total"] = max(_a_int_seguro(reg[sym].get("apariciones_total"), 1), rep_e1)
            reg[sym]["ganadoras_hist"] = max(_a_int_seguro(reg[sym].get("ganadoras_hist"), 0), wins_e1)
            reg[sym]["wins_mes_actual"] = max(_a_int_seguro(reg[sym].get("wins_mes_actual"), 0), wins_mes_v)
            if grad_90:
                reg[sym]["es_oro"] = True
                reg[sym]["graduada_90"] = True

            est_prev = str(reg[sym].get("estado") or "").upper()
            f_gan_prev = str(reg[sym].get("fecha_ganadora") or "")[:10]
            es_nueva_ola = (est_prev == "GANADORA" and f_gan_prev and f_gan_prev < fecha_hoy and (wins_mes_v >= 1 or info_c.get("en_radar_activo_e1") or prio_e2))
            if es_nueva_ola or ((info_c.get("en_radar_activo_e1") or prio_e2) and est_prev in ("EXPIRADA", "INVALIDADA")):
                reg[sym]["estado"] = "PENDIENTE"
                reg[sym]["fecha_verde"] = fecha_hoy
                reg[sym]["ts_verde"] = ts_now
                reg[sym]["ts_amarillo"] = ""
                reg[sym]["ts_rojo"] = ""
                reg[sym]["max_subida_pct"] = 0.0
                reg[sym]["retorno_actual_pct"] = 0.0
                reg[sym]["color_actual"] = "VERDE"
                reg[sym]["historial_colores"] = [{"color": "VERDE", "ts": ts_now}]
                reg[sym]["ruta_colores_txt"] = "🟢"
                reg[sym]["precio_verde"] = _a_float_seguro(info_c.get("precio_actual_e1"), 0.0)
            if str(reg[sym].get("estado") or "PENDIENTE").upper() == "PENDIENTE" and not prio_e2:
                _registrar_transicion_color(reg[sym], etapa_e1, ts_now)

    ctx["puente_cazador"] = puente_caz
    ctx["cazador_unificado_rows"] = cazador_unificado_rows
    ctx["ultimas_cazador_syms"] = ultimas_cazador_syms
    ctx["base_excel"] = cargar_base_excel_existente()
    data["ultima_actualizacion"] = ts_now
    ctx["data_ganadoras"] = data
    ctx["fecha_hoy"] = fecha_hoy
    ctx["ts_now"] = ts_now
    return ctx

def paso_2_obtener_mercado(ctx: dict) -> dict:
    log.info("[PASO 2/6] Consultando mercado Spot y Futuros en Binance...")
    session = crear_sesion_binance()
    activos, tickers, vol_fut = obtener_datos_binance(session)
    ctx["session"] = session
    ctx["activos"] = activos
    ctx["vol_fut"] = vol_fut
    mapa_mkt = {}
    web_spot = []
    for t in tickers:
        sym = t.get("symbol", "")
        if not sym.endswith("USDT") or sym not in activos:
            continue
        _, base = _normalizar_sym_base(sym)
        if not base:
            continue
        try:
            lp = float(t["lastPrice"])
            pct = float(t["priceChangePercent"])
            vq = float(t["quoteVolume"])
            hp = float(t["highPrice"])
            lowp = float(t["lowPrice"])
            if lp <= 0 or lp > MAX_PRECIO_SPOT_USD:
                continue
            rango = hp - lowp
            pos_rango = ((lp - lowp) / rango) if rango > 0 else 0.5
            item = {
                "symbol": sym,
                "base": base,
                "precio_f": lp,
                "pct_24h": pct,
                "vol_spot": vq,
                "vol_total": vq + vol_fut.get(sym, 0.0),
                "high_f": hp,
                "low_f": lowp,
                "pos_rango_24h": pos_rango,
            }
            mapa_mkt[sym] = item
            if item["vol_total"] >= 200_000:
                web_spot.append(item)
        except Exception:
            continue
    ctx["mapa_mkt"] = mapa_mkt
    ctx["web_spot"] = web_spot
    ctx["mercado_ok"] = bool(mapa_mkt)
    return ctx


# ==============================================================================
# 6. SINCRONIZACIÓN E1 <-> E2, ACTUALIZACIÓN EXCEL Y REPORTE TELEGRAM (V8.6)
# ==============================================================================
def _evaluar_candidatos_tecnicos(ctx: dict) -> list:
    session = ctx.get("session")
    mapa_mkt = ctx.get("mapa_mkt") or {}
    puente = ctx.get("puente_cazador") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    radar_activos = set(ctx.get("ultimas_cazador_syms") or [])

    # PASO 1: Solo monedas que provengan de Cazador Táctico (sin relleno libre de Spot)
    # 1) Prioridad: activas en Radar Cazador / prioridad Etapa 2 / graduadas
    prioritarios = []
    for s, p_info in puente.items():
        if s not in mapa_mkt:
            continue
        es_cazador_valido = bool(
            p_info.get("en_cazador")
            or s in radar_activos
            or p_info.get("prioridad_etapa2_hoy")
            or p_info.get("graduada_90")
        )
        if not es_cazador_valido:
            continue
        es_prio = bool(
            s in radar_activos
            or p_info.get("prioridad_etapa2_hoy")
            or p_info.get("en_radar_activo_e1")
            or p_info.get("graduada_90")
        )
        if es_prio and s not in prioritarios:
            prioritarios.append(s)

    # 2) Resto válido de Cazador Táctico (excluyendo monedas fuera de Cazador)
    secundarios = []
    for s, p_info in puente.items():
        if s not in mapa_mkt or s in prioritarios or s in secundarios:
            continue
        if p_info.get("en_cazador"):
            secundarios.append(s)
    for s, r_info in reg.items():
        if s in mapa_mkt and s not in prioritarios and s not in secundarios:
            if r_info.get("en_cazador") or str(r_info.get("origen") or "").upper() == "CAZADOR_TACTICO":
                secundarios.append(s)

    candidatos_syms = (prioritarios + secundarios)[:10]
    resultados = []

    if not session or not candidatos_syms:
        return resultados

    def _worker(sym: str):
        mkt = mapa_mkt[sym]
        tec = analizar_tecnico_pre_explosion(session, sym)
        p_caz = puente.get(sym, {})
        r_reg = reg.get(sym, {})

        etapa_e1 = str(p_caz.get("etapa_e1") or r_reg.get("color_actual") or "VERDE").upper()
        prob_e1 = _normalizar_pct_100(p_caz.get("prob_ia_e1") or r_reg.get("prob_ia_e1"), 75.0)
        rep_e1 = max(1, _a_int_seguro(p_caz.get("rep_e1") or r_reg.get("recurrencia_cazador"), 1))
        ob_vivo = _a_float_seguro(tec.get("ob_ratio_live"), _a_float_seguro(p_caz.get("ob_ratio_e1"), 1.15))
        vol_1h = _a_float_seguro(tec.get("vol_surge"), 1.0)
        vol_15m = _a_float_seguro(tec.get("vol_ratio_15m"), 1.0)
        rsi_1h = _a_float_seguro(tec.get("rsi_1h"), 50.0)
        spread_15m = _a_float_seguro(tec.get("spread_ma_pct"), 9.99)
        gatillo_15m = bool(tec.get("gatillo_15m"))

        # Checklist de Precisión (6 leyes / criterios operativos)
        c_ob = ob_vivo >= 1.43
        c_v1h = vol_1h >= 1.25
        c_rsi = 33.0 <= rsi_1h <= 68.0
        c_spr = spread_15m <= 2.20
        c_rep = rep_e1 >= 3
        c_v15 = vol_15m >= 1.35
        checks_ok = int(c_ob) + int(c_v1h) + int(c_rsi) + int(c_spr) + int(c_rep) + int(c_v15)

        faltantes = []
        if not c_v1h:
            faltantes.append(f"Vol 1h ({vol_1h:.2f}x -> >=1.25x)")
        if not c_v15:
            faltantes.append(f"Vol 15m ({vol_15m:.2f}x -> >=1.35x)")
        if not c_spr:
            faltantes.append(f"Spread 15m ({spread_15m:.2f}% -> <=2.20%)")
        if not c_ob:
            faltantes.append(f"OB ({ob_vivo:.2f}x -> >=1.43x)")
        if not c_rsi:
            faltantes.append(f"RSI 1h ({rsi_1h:.1f} -> 33-68)")

        es_radar_e1 = sym in radar_activos or bool(p_caz.get("en_radar_activo_e1")) or bool(p_caz.get("prioridad_etapa2_hoy"))
        bonus_sync = 18.0 if es_radar_e1 else (6.0 if p_caz.get("en_cazador") else 0.0)
        score_comb = round(min(99.9, 0.50 * tec.get("score_tecnico", 50) + 0.35 * prob_e1 + 0.15 * (checks_ok / 6.0 * 100.0) + bonus_sync), 1)
        precision_pct = int(round((0.45 * (checks_ok / 6.0) + 0.35 * min(1.0, prob_e1 / 100.0) + 0.20 * (1.0 if es_radar_e1 else 0.6)) * 100))

        precio = float(mkt["precio_f"])
        sl_prec = precio * (1.0 + STOP_LOSS_PRECISION_PCT)
        tp1_prec = precio * (1.0 + TP1_MEDIANA_ROJAS_PCT)
        tp2_prec = precio * (1.0 + TP2_MEDIA_ROJAS_PCT)

        return {
            "symbol": sym,
            "base": mkt["base"],
            "precio": precio,
            "pct_24h": float(mkt["pct_24h"]),
            "vol_24h_m": round(mkt.get("vol_spot", 0.0) / 1_000_000.0, 2),
            "etapa": etapa_e1,
            "prob_e1": prob_e1,
            "rep_e1": rep_e1,
            "es_radar_e1": es_radar_e1,
            "en_cazador": bool(p_caz.get("en_cazador") or sym in reg),
            "score_comb": score_comb,
            "precision_pct": precision_pct,
            "checks_ok": checks_ok,
            "faltantes_txt": " + ".join(faltantes[:2]) if faltantes else "Listo / Gatillo",
            "gatillo_15m": gatillo_15m,
            "rsi_1h": rsi_1h,
            "vol_surge": vol_1h,
            "vol_ratio_15m": vol_15m,
            "ob_ratio": ob_vivo,
            "spread_ma_pct": spread_15m,
            "estructura_1d": tec.get("estructura_1d", "Suelo / Base 1d"),
            "motivo_15m": tec.get("motivo_15m", ""),
            "sl_prec": sl_prec,
            "tp1_prec": tp1_prec,
            "tp2_prec": tp2_prec,
        }

    with ThreadPoolExecutor(max_workers=MAX_WORKERS_BINANCE) as ex:
        futuros = {ex.submit(_worker, s): s for s in candidatos_syms}
        for fut in as_completed(futuros):
            try:
                resultados.append(fut.result())
            except Exception as e:
                log.debug(f"Error evaluando {futuros[fut]}: {e}")

    # Ordenar: primero Radar E1 activo + Gatillo 15m, luego Score combinado
    resultados.sort(
        key=lambda x: (x["es_radar_e1"], x["gatillo_15m"], x["score_comb"]),
        reverse=True,
    )
    return resultados

def _actualizar_excel_sincronizado(ctx: dict, candidatos: list) -> None:
    if not os.path.exists(EXCEL_PRE_FILE):
        log.warning(f"No existe {EXCEL_PRE_FILE} para actualizar.")
        return

    ts_now = str(ctx.get("ts_now") or ahora_art().strftime("%Y-%m-%d %H:%M"))
    n_spot = len(ctx.get("mapa_mkt") or {})

    try:
        wb = openpyxl.load_workbook(EXCEL_PRE_FILE)
        for sh_name in wb.sheetnames:
            ws = wb[sh_name]
            val_a1 = ws["A1"].value
            if isinstance(val_a1, str) and "ART" in val_a1:
                nuevo_a1 = re.sub(r"\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}(?::\d{2})?\s+ART", f"{ts_now} ART", val_a1)
                nuevo_a1 = re.sub(r"\d+\s+MONEDAS", f"{n_spot} MONEDAS", nuevo_a1)
                ws["A1"].value = nuevo_a1

        if "2_CANDIDATAS_PRE_EXPLOSION" in wb.sheetnames and candidatos:
            ws2 = wb["2_CANDIDATAS_PRE_EXPLOSION"]
            max_fill = min(len(candidatos), max(0, ws2.max_row - 1))
            for idx in range(max_fill):
                row_excel = idx + 2
                c = candidatos[idx]
                ws2.cell(row=row_excel, column=1, value=c["base"])
                ws2.cell(row=row_excel, column=2, value=c["etapa"])
                ws2.cell(row=row_excel, column=3, value="SÍ" if c["checks_ok"] >= 3 else "PARCIAL")
                ws2.cell(row=row_excel, column=4, value=c["score_comb"])
                ws2.cell(row=row_excel, column=5, value=c["precio"])
                ws2.cell(row=row_excel, column=6, value=c["pct_24h"])
                ws2.cell(row=row_excel, column=8, value=c["vol_24h_m"])
                ws2.cell(row=row_excel, column=9, value="SÍ" if c["gatillo_15m"] else "NO")
                ws2.cell(row=row_excel, column=10, value=c["rsi_1h"])
                ws2.cell(row=row_excel, column=11, value=c["ob_ratio"])
                ws2.cell(row=row_excel, column=12, value=c["estructura_1d"])
                ws2.cell(row=row_excel, column=13, value=round(c["sl_prec"], 8))
                ws2.cell(row=row_excel, column=14, value=round(c["tp1_prec"], 8))
                ws2.cell(row=row_excel, column=15, value=round(c["tp2_prec"], 8))

        wb.save(EXCEL_PRE_FILE)
        log.info(f"Excel '{EXCEL_PRE_FILE}' sincronizado con corte {ts_now} ART.")
    except Exception as e:
        log.warning(f"No se pudo actualizar '{EXCEL_PRE_FILE}': {e}")

def _guardar_reporte_json(ctx: dict, candidatos: list) -> None:
    radar_activos_bases = []
    puente = ctx.get("puente_cazador") or {}
    for s in (ctx.get("ultimas_cazador_syms") or []):
        base = puente.get(s, {}).get("ticker") or s.replace("USDT", "")
        if base not in radar_activos_bases:
            radar_activos_bases.append(base)

    payload = {
        "version": "V8.6-SYNC",
        "fecha_art": ctx.get("fecha_hoy"),
        "timestamp_art": ctx.get("ts_now"),
        "universo_spot": len(ctx.get("mapa_mkt") or {}),
        "puente_consolidado": len(puente),
        "radar_activo_e1": radar_activos_bases,
        "top_candidatos": candidatos[:15],
    }
    try:
        with open(REPORTE_IA_PRE_FILE, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"No se pudo guardar {REPORTE_IA_PRE_FILE}: {e}")

    try:
        data_g = ctx.get("data_ganadoras") or {}
        data_g["ultima_actualizacion"] = ctx.get("ts_now")
        with open(HISTORIAL_GANADORAS_FILE, "w", encoding="utf-8") as f:
            json.dump(data_g, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"No se pudo guardar {HISTORIAL_GANADORAS_FILE}: {e}")

def _construir_mensaje_telegram(ctx: dict, candidatos: list) -> str:
    ts_now = ctx.get("ts_now") or ahora_art().strftime("%Y-%m-%d %H:%M")
    n_spot = len(ctx.get("mapa_mkt") or {})
    n_puente = len(ctx.get("puente_cazador") or {})
    puente = ctx.get("puente_cazador") or {}
    radar_bases = [
        puente.get(s, {}).get("ticker") or s.replace("USDT", "")
        for s in (ctx.get("ultimas_cazador_syms") or [])
    ]
    radar_txt = ", ".join(radar_bases) if radar_bases else "Sin activas en radar"
    top5 = candidatos[:5]

    lineas = [
        "<b>⚡ PRE-EXPLOSIÓN V8.6 — SYNC CAZADOR TÁCTICO</b>",
        f"🕒 <code>{html.escape(str(ts_now))} ART</code> | Spot: <b>{n_spot}</b> | Puente E1: <b>{n_puente}</b>",
        f"🎯 Radar E1 activo: <code>{html.escape(radar_txt)}</code>",
        "",
    ]
    if not top5:
        lineas.append("<i>Sin candidatos técnicos activos en esta corrida.</i>")
    else:
        for idx, c in enumerate(top5, 1):
            ico = "🔴" if c["etapa"] == "ROJO" else ("🟡" if c["etapa"] == "AMARILLO" else "🟢")
            tag_e1 = " [RADAR E1]" if c["es_radar_e1"] else (" [CAZADOR]" if c["en_cazador"] else "")
            gat = " ⚡GATILLO 15M" if c["gatillo_15m"] else ""
            lineas.append(
                f"<b>{idx}. {html.escape(c['base'])}</b> {ico}<code>{html.escape(c['etapa'])}</code>{html.escape(tag_e1)}{gat} | Prec <b>{c['precision_pct']}%</b> | Sc <b>{c['score_comb']:.1f}</b>"
            )
            lineas.append(
                f"   • <code>{formatear_precio(c['precio'])}</code> (24h: <code>{c['pct_24h']:+.2f}%</code>) | Blind E1: <code>{c['prob_e1']:.0f}%</code> | Rep: <code>{c['rep_e1']}x</code>"
            )
            lineas.append(
                f"   • RSI1h <code>{c['rsi_1h']:.1f}</code> | V1h/15m <code>{c['vol_surge']:.2f}x</code>/<code>{c['vol_ratio_15m']:.2f}x</code> | OB <code>{c['ob_ratio']:.2f}x</code> | ({c['checks_ok']}/6)"
            )
            lineas.append(
                f"   • Falta: <i>{html.escape(c['faltantes_txt'])}</i> | SL <code>{formatear_precio(c['sl_prec'])}</code> | TP1 <code>{formatear_precio(c['tp1_prec'])}</code>"
            )

    lineas.append("")
    lineas.append(f"📁 Excel sync: <code>{html.escape(EXCEL_PRE_FILE)}</code>")
    return "\n".join(lineas)

def enviar_reporte_telegram(ctx: dict, candidatos: list) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        log.warning("Telegram no configurado (falta TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID). Se omite envío.")
        return

    texto = _limpiar_html_seguro(_construir_mensaje_telegram(ctx, candidatos))
    base_api = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto,
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if TELEGRAM_TOPIC_ID and str(TELEGRAM_TOPIC_ID).isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)

    try:
        r = requests.post(f"{base_api}/sendMessage", data=payload, timeout=12)
        if r.status_code == 200:
            log.info("Mensaje sincronizado de Pre-Explosión V8.6 enviado a Telegram.")
        else:
            log.warning(f"Fallo al enviar mensaje a Telegram ({r.status_code}): {r.text[:250]}")
    except Exception as e:
        log.error(f"Error de red enviando mensaje a Telegram: {e}")

    if os.path.exists(EXCEL_PRE_FILE):
        try:
            doc_payload = {
                "chat_id": TELEGRAM_CHAT_ID,
                "caption": f"📊 {EXCEL_PRE_FILE} — {ctx.get('ts_now', '')} ART (V8.6-SYNC)",
            }
            if TELEGRAM_TOPIC_ID and str(TELEGRAM_TOPIC_ID).isdigit():
                doc_payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
            with open(EXCEL_PRE_FILE, "rb") as f_doc:
                rd = requests.post(
                    f"{base_api}/sendDocument",
                    data=doc_payload,
                    files={"document": (EXCEL_PRE_FILE, f_doc, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                    timeout=25,
                )
            if rd.status_code == 200:
                log.info("Archivo Excel sincronizado enviado a Telegram.")
            else:
                log.warning(f"Fallo al enviar Excel a Telegram ({rd.status_code}): {rd.text[:250]}")
        except Exception as e:
            log.error(f"Error de red enviando Excel a Telegram: {e}")

def main() -> dict:
    ctx = {"dt_art": ahora_art()}
    ctx = paso_1_hidratar_registro(ctx)
    ctx = paso_2_obtener_mercado(ctx)
    candidatos = _evaluar_candidatos_tecnicos(ctx)
    ctx["candidatos_tecnicos"] = candidatos
    _actualizar_excel_sincronizado(ctx, candidatos)
    _guardar_reporte_json(ctx, candidatos)
    enviar_reporte_telegram(ctx, candidatos)
    log.info(f"[FIN V8.6-SYNC] Ejecución completada. Candidatos evaluados: {len(candidatos)}")
    return ctx

if __name__ == "__main__":
    main()
