#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bot_pre_explosion.py — ETAPA 2 (V8.4 SINCRONIZACIÓN TOTAL E1 <-> E2 <-> GANADORAS BINANCE)
Mejoras V8.4:
1. Destrabe de monedas PRIORIDAD_ETAPA_2 / recién graduadas en bloque VERDE (1/3)
   aunque aún no acumulen >= 4 apariciones históricas en el checklist.
2. Exportación en reporte_ia_pre_explosion.json de bloques de retroalimentación hacia
   Cazador Táctico y Central Web (ganadoras_confirmadas_e2, rojas_en_gatillo,
   pre_limit_candidatas, invalidadas_e2).
3. Refresco completo (sin recorte .tail(250) y ordenado cronológicamente) de la hoja
   11_CAZADOR_TACTICO_UNIFICADO dentro del Excel V2 autocontenido, con mapeo exacto
   de columnas de Cazador Táctico (ETAPA ACTUAL, BLINDAJE IA, ACCIÓN / PRIORIDAD).
4. Umbral de invalidación unificado en -7.0% con Cazador Táctico.
5. Fórmula Excel en 9_CHECKLIST_POTENCIAL separando F3: Escaló y F4: No Agot.
   (1 punto cada una sobre 4) y formato limpio de ruta de colores en Telegram.
"""

import sys
import json
import os
import re
import html
import glob
import time
import logging
import subprocess
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, date, timezone, timedelta

# ==============================================================================
# AUTO-INSTALACIÓN SEGURA DE DEPENDENCIAS
# ==============================================================================
for mod, pkg in [
    ("requests", "requests"),
    ("pandas", "pandas"),
    ("numpy", "numpy"),
    ("openpyxl", "openpyxl"),
    ("google.genai", "google-genai"),
]:
    try:
        __import__(mod)
    except ImportError:
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])
        except Exception:
            pass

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

HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
HISTORIAL_PERLAS_FILE = "historial_perlas.json"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"
EXCEL_CAZADOR_FILE = "HISTORICO_CAZADOR_TACTICO.xlsx"

REPORTE_IA_PRE_FILE = "reporte_ia_pre_explosion.json"
EXCEL_PRE_FILE = "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v2.xlsx"

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]

# Reglas operativas, rotación y ciclo de vida (calibradas con auditoría Nov-Dic 2026)
UMBRAL_GRADUACION_E1 = 90.0
UMBRAL_GANADORA_PCT = 8.0
UMBRAL_EXPLOSION_24H_PCT = 15.0        # Si ya subió >= +15% en 24h en Binance, ya explotó (cierra como GANADORA)
MAX_VAR_24H_ANTES_EXPLOSION = 12.0     # Tope máximo 24h para seguir en semáforo ROJO ("antes de explosión")
UMBRAL_STOP_INVALIDACION_PCT = -7.0    # Unificado con Cazador Táctico (-7.0%)
VENTANA_MADURACION_DIAS = 30
MAX_HORAS_EN_ROJO_SIN_DETONAR = 168.0  # 7 días exactos
MAX_PRECIO_SPOT_USD = 100.0

# Objetivos calibrados con las 530 Rojas ganadoras de Noviembre 2026
STOP_LOSS_PRECISION_PCT = -0.035   # -3.5% stop ajustado en compresión
TP1_MEDIANA_ROJAS_PCT = 0.155      # +15.5% mediana exacta de 530 Rojas ganadoras
TP2_MEDIA_ROJAS_PCT = 0.235        # +23.5% promedio histórico de expansión

# Umbrales base de Checklist en 3 niveles (editables en fila 4 de 9_CHECKLIST_POTENCIAL)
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
    # bStocks / Acciones tokenizadas terminadas en B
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
    adapter = requests.adapters.HTTPAdapter(pool_connections=20, pool_maxsize=20)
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
                if col_mon_r:
                    if col_fec_r:
                        df_reg["_dt_sort"] = pd.to_datetime(df_reg[col_fec_r], errors="coerce")
                        df_reg = df_reg.sort_values("_dt_sort", kind="mergesort").reset_index(drop=True)
                    df_reg["base_clean"] = df_reg[col_mon_r].astype(str).str.strip().str.upper()

                    for base, grp in df_reg.groupby("base_clean"):
                        sym, b_ok = _normalizar_sym_base(base)
                        if not sym:
                            continue
                        wins_8 = int(grp["Resultado Auditado"].astype(str).str.contains("REBOTE_EXITOSO|GANADORA", na=False).sum()) if "Resultado Auditado" in grp.columns else 0
                        ult_f = grp.iloc[-1]
                        prim_f = grp.iloc[0]
                        p_ult = _a_float_seguro(ult_f.get("Precio Inicial ($)"), 0.0)
                        p_ref = _a_float_seguro(prim_f.get("Precio Inicial ($)"), 0.0) or p_ult
                        prob_hist = _normalizar_pct_100(
                            ult_f.get("Prob. IA (%)") if "Prob. IA (%)" in grp.columns else ult_f.get("Blindaje (%)"),
                            75.0,
                        )
                        entrega_txt = str(ult_f.get("Entrega a Pre-Explosión (Ley 1)") or "").upper()
                        f_ult_str = str(ult_f.get(col_fec_r) or fecha_hoy)[:10] if col_fec_r else fecha_hoy
                        f_prim_str = str(prim_f.get(col_fec_r) or fecha_hoy)[:10] if col_fec_r else fecha_hoy
                        es_aprobada_hoy = ("APROBADA" in entrega_txt) and (f_ult_str == fecha_hoy)
                        _upsert_puente(
                            puente, sym, b_ok,
                            etapa_e1=ult_f.get("Catalogación") or "VERDE",
                            prob_ia_e1=91.0 if es_aprobada_hoy and prob_hist < 90.0 else prob_hist,
                            precio_e1=p_ref,
                            precio_actual_e1=p_ult,
                            estructura_1d_e1=ult_f.get("Estructura 1D") or "Suelo / Base 1d",
                            ventana_e1=ult_f.get("Ventana Tiempo Subida (Similitud)") or "2-4 días",
                            dictamen_e1=ult_f.get("Motivo / Diagnóstico 6 Leyes") or "",
                            accion_e1=entrega_txt,
                            fib_e1=_a_float_seguro(ult_f.get("Fibonacci"), 0.5),
                            rep_e1=int(len(grp)),
                            wins_e1=wins_8,
                            fecha_e1=f_ult_str if es_aprobada_hoy else f_prim_str,
                            en_radar_activo_e1=es_aprobada_hoy,
                            en_cazador=True,
                            graduada_90=bool(es_aprobada_hoy or prob_hist >= UMBRAL_GRADUACION_E1),
                        )

                    for _, r_row in df_reg.iterrows():
                        s_u, b_u = _normalizar_sym_base(r_row.get(col_mon_r))
                        if not s_u:
                            continue
                        cazador_unificado_rows.append({
                            "Fecha": str(r_row.get(col_fec_r) or fecha_hoy)[:10] if col_fec_r else fecha_hoy,
                            "Moneda": b_u,
                            "Catalogación": str(r_row.get("Catalogación") or "VERDE"),
                            "Prob. IA (%)": _normalizar_pct_100(
                                r_row.get("Prob. IA (%)") if "Prob. IA (%)" in df_reg.columns else r_row.get("Blindaje (%)"),
                                75.0,
                            ),
                            "Precio Inicial ($)": _a_float_seguro(r_row.get("Precio Inicial ($)"), 0.0),
                            "Estructura 1D": str(r_row.get("Estructura 1D") or "Suelo / Base 1d"),
                            "Entrega Pre-Explosión": str(r_row.get("Entrega a Pre-Explosión (Ley 1)") or "SEGUIMIENTO"),
                            "Resultado Auditado": str(r_row.get("Resultado Auditado") or "PENDIENTE"),
                            "Diagnóstico 6 Leyes": str(r_row.get("Motivo / Diagnóstico 6 Leyes") or ""),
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

            if "11_CAZADOR_TACTICO_UNIFICADO" in hojas_v2:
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
                            etapa_e1=ult.get("Catalogación") or ult.get("Etapa / Blindaje") or "VERDE",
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
                    if not cazador_unificado_rows:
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

    log.info(f"Puente Unificado V8.4 cargado: {len(puente)} monedas únicas consolidadas ({len(cazador_unificado_rows)} filas Cazador).")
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

def _estimar_prob_rebote_real(app: int, gan: int, pos_r: float, est_str: str, esc_str: str, prob_ia_e1: float) -> float:
    base = 0.42
    if prob_ia_e1 >= 90.0:
        base += 0.14
    elif prob_ia_e1 >= 80.0:
        base += 0.08
    if app >= 15:
        base += 0.14
    elif app >= 6:
        base += 0.10
    elif app >= 3:
        base += 0.06
    if gan >= 1:
        base += min(0.14, 0.07 + gan * 0.02)
    est_u = est_str.upper()
    if pos_r <= 0.35 or "SUELO" in est_u or "BASE" in est_u or "PISO" in est_u:
        base += 0.07
    if "SÍ" in esc_str.upper() or "SI" in esc_str.upper() or "🚀" in esc_str:
        base += 0.05
    return round(min(0.94, max(0.35, base)), 3)

def _evaluar_checklist_3_niveles(r: dict) -> dict:
    app = _a_float_seguro(r.get("apariciones_total"), 0.0)
    prob_reb = _normalizar_ratio_0_1(r.get("prob_rebote_pct"), 0.0)
    esc_raw = str(r.get("escalo_color") or "").strip().upper()
    est_raw = str(r.get("estructura_actual") or "").strip().upper()

    f_ap = 1 if app >= CHECKLIST_MIN_APARICIONES else 0
    f_reb = 1 if prob_reb >= CHECKLIST_MIN_PROB_REBOTE else 0
    f_esc = 1 if ("SÍ" in esc_raw or "SI" in esc_raw or "🚀" in esc_raw) else 0
    f_est = 0 if ("AGOTADA" in est_raw or "CAÍDA LIBRE" in est_raw) else 1
    pts = f_ap + f_reb + f_esc + f_est

    if pts == 4:
        nivel = "🥇 PRIORIDAD ALTA (4/4)"
    elif pts == 3:
        nivel = "👀 RADAR / VIGILAR (3/4)"
    else:
        nivel = "⛔ DESCARTAR / ESPERA"

    if nivel == "⛔ DESCARTAR / ESPERA":
        ref = "Sin prioridad"
    elif prob_reb >= 0.80:
        ref = "+15.5% a +23.5% (rebote 0-3d)"
    else:
        ref = "+8% a +15.5% (ventana 0-3d)"

    return {
        "pts": pts,
        "nivel": nivel,
        "ref": ref,
        "f_ap": f_ap,
        "f_reb": f_reb,
        "f_esc": f_esc,
        "f_est": f_est,
    }

def _catalogar_fila(r: dict) -> str:
    chk = _evaluar_checklist_3_niveles(r)
    tags = [chk["nivel"]]
    if r.get("prioridad_etapa2_hoy"):
        tags.append("🎯 PRIORIDAD_E2")
    if r.get("gatillo_15m"):
        tags.append("⚡ GATILLO_15M")
    if _a_int_seguro(r.get("wins_mes_actual"), 0) >= 1:
        tags.append(f"🌊 OLA_{_a_int_seguro(r.get('wins_mes_actual'), 0) + 1}")
    if r.get("graduada_90"):
        tags.append("GRADUADA_90%")
    app = _a_float_seguro(r.get("apariciones_total"), 0.0)
    gan = _a_float_seguro(r.get("ganadoras_hist"), 0.0)
    prob_reb = _normalizar_ratio_0_1(r.get("prob_rebote_pct"), 0.5)
    pos_r = _normalizar_ratio_0_1(r.get("pos_rango_pct"), 0.5)
    esc = str(r.get("escalo_color") or "")
    est = str(r.get("estructura_actual") or "")
    if app >= 12 and ("SÍ" in esc.upper() or "SI" in esc.upper() or prob_reb >= 0.68 or pos_r <= 0.20):
        tags.append("RESORTE_PISO")
    elif app >= 5:
        tags.append("REINCIDENTE")
    if gan >= 1:
        tags.append("CON_HISTORIAL_GANADOR")
    if (pos_r <= 0.35) or ("PISO" in est.upper()) or ("BASE" in est.upper()) or ("SUELO" in est.upper()):
        tags.append("EN_BASE_PISO")
    return " | ".join(tags)

def construir_embudo_top10_top5(activas_ranking: list, rojas_precision: list) -> tuple:
    top_5_operar = []
    set_top5 = set()

    for idx, r_it in enumerate(rojas_precision[:5], 1):
        it = dict(r_it)
        p_act = _a_float_seguro(it.get("precio_actual"), 0.0)
        it["rank_top10"] = idx
        it["rank_top5"] = idx
        it["score_potencial_99"] = _a_float_seguro(it.get("precision_pct"), 0.0)
        it["es_roja_confirmada"] = True
        it["esta_comprimida"] = bool(it.get("pts_precision", 0) >= 5 or it.get("pre_limit_ok"))
        it["precio_entrada_sug"] = p_act
        it["stop_loss_sug"] = round(p_act * (1.0 + STOP_LOSS_PRECISION_PCT), 8) if p_act > 0 else 0.0
        it["tp1_sug"] = round(p_act * (1.0 + TP1_MEDIANA_ROJAS_PCT), 8) if p_act > 0 else 0.0
        tag_g = "⚡ GATILLO 15M (6/6)" if it.get("pts_precision", 0) == 6 else f"ROJA PRECISIÓN ({it.get('pts_precision', 0)}/6)"
        it["estado_embudo"] = f"🔥 TOP 5 OPERAR (#{idx}) • {tag_g}"
        it["accion_matriz_e2"] = "EJECUTAR_COMPRA_INMEDIATA" if it.get("pts_precision", 0) == 6 else "PRE_GATILLO_LIMIT"
        top_5_operar.append(it)
        set_top5.add(it["symbol"])

    top_10_potencial = list(top_5_operar)

    for r_it in rojas_precision[5:]:
        if len(top_10_potencial) >= 10:
            break
        if r_it["symbol"] in set_top5:
            continue
        it = dict(r_it)
        rk10 = len(top_10_potencial) + 1
        p_act = _a_float_seguro(it.get("precio_actual"), 0.0)
        it["rank_top10"] = rk10
        it["rank_top5"] = 0
        it["score_potencial_99"] = _a_float_seguro(it.get("precision_pct"), 0.0)
        it["es_roja_confirmada"] = True
        it["esta_comprimida"] = False
        it["precio_entrada_sug"] = p_act
        it["stop_loss_sug"] = round(p_act * (1.0 + STOP_LOSS_PRECISION_PCT), 8) if p_act > 0 else 0.0
        it["tp1_sug"] = round(p_act * (1.0 + TP1_MEDIANA_ROJAS_PCT), 8) if p_act > 0 else 0.0
        it["estado_embudo"] = f"👁️ TOP 10 POTENCIAL (#{rk10}) • VIGILAR GATILLO"
        it["accion_matriz_e2"] = "VIGILAR_COMPRESION"
        top_10_potencial.append(it)
        set_top5.add(it["symbol"])

    if len(top_10_potencial) < 10:
        for c in activas_ranking:
            if len(top_10_potencial) >= 10:
                break
            if c.get("estado") != "PENDIENTE" or c["symbol"] in set_top5:
                continue
            if _a_float_seguro(c.get("subida_24h_dia_pct"), 0.0) >= MAX_VAR_24H_ANTES_EXPLOSION:
                continue
            if "DESCARTAR" in str(c.get("checklist_nivel") or "").upper() and not c.get("prioridad_etapa2_hoy"):
                continue
            est_1d = str(c.get("estructura_1d") or c.get("estructura_actual") or "")
            if "CAÍDA LIBRE" in est_1d.upper() or "TRAMO ALTO" in est_1d.upper():
                continue
            it = dict(c)
            rk10 = len(top_10_potencial) + 1
            p_act = _a_float_seguro(it.get("precio_actual"), 0.0)
            it["rank_top10"] = rk10
            it["rank_top5"] = 0
            it["score_potencial_99"] = float(_a_int_seguro(it.get("prob_rojo_pct"), 60))
            it["precio_entrada_sug"] = p_act
            it["stop_loss_sug"] = round(p_act * (1.0 + STOP_LOSS_PRECISION_PCT), 8) if p_act > 0 else 0.0
            it["tp1_sug"] = round(p_act * (1.0 + TP1_MEDIANA_ROJAS_PCT), 8) if p_act > 0 else 0.0
            it["estado_embudo"] = f"👁️ TOP 10 POTENCIAL (#{rk10}) • SEGUIMIENTO"
            it["accion_matriz_e2"] = "VIGILAR_COMPRESION"
            top_10_potencial.append(it)
            set_top5.add(it["symbol"])

    return top_10_potencial, top_5_operar

def _construir_autopsia_ganadoras(ganadoras_spot_top15: list, reg: dict, puente_caz: dict, traz_lookup: dict) -> list:
    autopsia = []
    for _, g in enumerate(ganadoras_spot_top15, 1):
        sym, tk = _normalizar_sym_base(g.get("symbol") or g.get("base"))
        if not sym:
            continue
        p_act = _a_float_seguro(g.get("precio_f"), 0.0)
        pct_24h = _a_float_seguro(g.get("pct_24h"), 0.0)
        vol_m = round(_a_float_seguro(g.get("vol_total"), 0.0) / 1e6, 2)

        r_it = reg.get(sym, {}) if isinstance(reg.get(sym), dict) else {}
        p_it = puente_caz.get(sym, {}) if isinstance(puente_caz.get(sym), dict) else {}
        t_it = traz_lookup.get(tk, {}) if isinstance(traz_lookup.get(tk), dict) else {}

        en_sistema = bool(r_it or p_it or t_it)
        if en_sistema:
            f_det = str(r_it.get("fecha_verde") or p_it.get("fecha_primera_e1") or p_it.get("fecha_e1") or "Registrada")[:10]
            p_det = _a_float_seguro(r_it.get("precio_verde") or p_it.get("precio_e1"), 0.0)
            app_tot = max(
                _a_int_seguro(r_it.get("apariciones_total"), 0),
                _a_int_seguro(p_it.get("rep_hist_e1") or p_it.get("rep_e1"), 0),
                _a_int_seguro(t_it.get("apariciones"), 0),
                1,
            )
            ruta = str(r_it.get("ruta_colores_txt") or "")
            if not ruta:
                col_c = str(r_it.get("color_actual") or p_it.get("etapa_e1") or t_it.get("color_actual") or "VERDE").upper()
                ruta = "🟢->🟡->🔴" if "ROJ" in col_c else ("🟢->🟡" if "AMARILL" in col_c else "🟢")
            ts_rojo = str(r_it.get("ts_rojo") or "-")
            ret_desde_det = round(((p_act - p_det) / p_det) * 100.0, 2) if p_det > 0 else pct_24h
            diag = "✅ ANTICIPADA POR EL SISTEMA (CERRADA GANADORA)"
        else:
            f_det = "-"
            p_det = 0.0
            app_tot = 0
            ruta = "Sin huella previa"
            ts_rojo = "-"
            ret_desde_det = 0.0
            diag = "❌ EXPLOSIÓN SÚBITA (SIN SEÑAL PREVIA)"

        autopsia.append({
            "rank_binance": len(autopsia) + 1,
            "ticker": tk,
            "symbol": sym,
            "precio_actual": p_act,
            "subida_24h_pct": round(pct_24h, 2),
            "vol_24h_m": vol_m,
            "diagnostico": diag,
            "fecha_1ra_deteccion": f_det,
            "precio_1ra_deteccion": p_det,
            "apariciones_previas": app_tot,
            "ruta_colores": ruta,
            "ts_entrada_rojo": ts_rojo,
            "retorno_desde_deteccion_pct": ret_desde_det,
        })
    return autopsia[:15]

def _evaluar_precision_trader_roja(it: dict, bench_ob: float = 1.45, bench_app: int = 4) -> dict:
    ob_v = _a_float_seguro(it.get("ob_ratio_real"), 1.0)
    vs_v = _a_float_seguro(it.get("vol_surge"), 1.0)
    rsi_v = _a_float_seguro(it.get("rsi_1h"), 50.0)
    sp_v = _a_float_seguro(it.get("spread_ma_pct"), 9.99)
    v15_v = _a_float_seguro(it.get("vol_ratio_15m"), 1.0)
    ap_v = _a_int_seguro(it.get("apariciones_total"), 1)
    gh_v = _a_int_seguro(it.get("ganadoras_hist"), 0)
    wm_v = _a_int_seguro(it.get("wins_mes_actual"), 0)
    pos_r = _normalizar_ratio_0_1(it.get("pos_rango_pct"), 0.50)
    gatillo_ok = bool(it.get("gatillo_15m", False))

    c_ob = ob_v >= bench_ob
    c_vs = vs_v >= 1.25
    c_rsi = 33.0 <= rsi_v <= 68.0
    c_sp = sp_v <= 2.20
    c_ap = ap_v >= bench_app
    c_v15 = v15_v >= 1.35

    cumplidos = []
    if c_ap:
        cumplidos.append(f"Hist({ap_v}x)")
    if wm_v >= 1:
        cumplidos.append(f"Ola#{wm_v + 1}")
    if pos_r <= 0.20 and ap_v >= 12:
        cumplidos.append(f"ResortePiso({pos_r*100:.0f}%)")
    if c_ob:
        cumplidos.append(f"OB {ob_v:.2f}x")
    if c_vs:
        cumplidos.append(f"Vol1h {vs_v:.2f}x")
    if c_rsi:
        cumplidos.append(f"RSI {rsi_v:.0f}")
    if c_sp:
        cumplidos.append(f"Nudo {sp_v:.2f}%")
    if c_v15:
        cumplidos.append(f"Vol15m {v15_v:.2f}x")

    faltantes = []
    if not c_vs:
        faltantes.append(f"Vol 1h ({vs_v:.2f}x -> >=1.25x)")
    if not c_v15:
        faltantes.append(f"Vol 15m ({v15_v:.2f}x -> >=1.35x)")
    if not c_sp:
        faltantes.append(f"Cerrar Spread 15m ({sp_v:.2f}% -> <=2.20%)")
    if not c_ob:
        faltantes.append(f"Presión OB ({ob_v:.2f}x -> >={bench_ob:.2f}x)")
    if not c_rsi:
        if rsi_v < 33.0:
            faltantes.append(f"Girar RSI 1h ({rsi_v:.1f} -> >=33.0)")
        else:
            faltantes.append(f"Enfriar RSI 1h ({rsi_v:.1f} -> <=68.0)")
    if not c_ap:
        faltantes.append(f"Apariciones ({ap_v} -> >={bench_app})")

    pts = int(c_ob) + int(c_vs) + int(c_rsi) + int(c_sp) + int(c_ap) + int(c_v15)
    precision_pct = int(round((pts / 6.0) * 100.0))

    todos_los_gatillos = (pts == 6) and gatillo_ok
    pre_limit_ok = (pts >= 4 and c_ob and sp_v <= 3.80) or (pts >= 4 and (c_sp or sp_v <= 3.50))

    if todos_los_gatillos:
        estado_txt = "🟢 DISPARO DE PRECISIÓN (COMPRAR MERCADO AHORA)"
        que_falta_txt = "⚡ LISTO: Todos los gatillos activos justo antes de la explosión (6/6)"
    elif pts == 5:
        estado_txt = "🟡 PRE-GATILLO LIMIT (50% SPOT + 50% -1.8%)"
        que_falta_txt = f"⏳ Casi listo ({pts}/6) • Falta: " + " + ".join(faltantes[:2])
    elif pre_limit_ok:
        estado_txt = "🟡 PRE-GATILLO LIMIT (50% SPOT + 50% -1.8%)"
        que_falta_txt = f"⏳ Pre-Limit ({pts}/6) • Falta: " + " + ".join(faltantes[:2])
    else:
        estado_txt = "🔴 EN COMPRESIÓN (ESPERAR CIERRE 15M)"
        que_falta_txt = f"⏳ Falta ({pts}/6): " + " + ".join(faltantes[:2]) if faltantes else "⏳ Esperar giro técnico"

    origen_proc = "✅ Cazador + Escalada" if it.get("en_cazador") else "✅ Radar Pre-Exp"
    if wm_v >= 1:
        origen_proc += f" • 🌊 Ola #{wm_v + 1}"
    elif pos_r <= 0.20 and ap_v >= 12:
        origen_proc += " • 🧲 Resorte Piso"
    proc_txt = f"{origen_proc} ({ap_v}x | {gh_v} Win)"

    return {
        "pts_precision": pts,
        "precision_pct": precision_pct,
        "pre_limit_ok": bool(pre_limit_ok),
        "todos_gatillos_ok": bool(todos_los_gatillos),
        "estado_precision": estado_txt,
        "que_falta_txt": que_falta_txt,
        "cumplidos_txt": ", ".join(cumplidos) if cumplidos else "Acumulación base",
        "procesos_previos_txt": proc_txt,
    }

def _calcular_bench_ob_y_app(base_excel: dict) -> tuple:
    df_reg = base_excel.get("registro_maestro", pd.DataFrame())
    bench_ob = 1.45
    bench_app = CHECKLIST_MIN_APARICIONES
    if not df_reg.empty and "Estado" in df_reg.columns:
        gan_df = df_reg[df_reg["Estado"].astype(str).str.contains("GANADORA", na=False)].copy()
        if len(gan_df) > 0 and "Bids/Asks" in gan_df.columns:
            s_ob = pd.to_numeric(gan_df["Bids/Asks"], errors="coerce").dropna()
            if len(s_ob) > 0:
                bench_ob = round(float(s_ob.median()), 2)
    return bench_ob, bench_app

def paso_3_evaluar_verdes_y_perdedoras(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 3/6] Evaluando universo completo, cierre contra Ganadoras Binance y precisión en Rojas...")
    data = ctx["data_ganadoras"]
    reg = data.setdefault("registro_verdes", {})
    mapa_mkt = ctx["mapa_mkt"]
    web_spot = ctx["web_spot"]
    fecha_hoy = ctx["fecha_hoy"]
    ts_now = ctx["ts_now"]
    dt_now = _extraer_dt_art(ctx)
    hoy_dt = dt_now.date()
    ultimas_cazador = ctx.get("ultimas_cazador_syms", set())

    perdedoras = sorted([x for x in web_spot if x["pct_24h"] < 0], key=lambda k: k["pct_24h"])[:10]
    for p in perdedoras:
        if p["pct_24h"] <= -10.0 or p["pos_rango_24h"] <= 0.12:
            p["estado_perd"] = "CAÍDA LIBRE"
        elif p["pos_rango_24h"] <= 0.30:
            p["estado_perd"] = "ZONA DE PISO / REBOTE"
        else:
            p["estado_perd"] = "RETROCESO CONTENIDO"

    ganadoras_24h_top15 = [
        x for x in sorted(web_spot, key=lambda k: k["pct_24h"], reverse=True)
        if x["pct_24h"] >= UMBRAL_GANADORA_PCT and _normalizar_sym_base(x.get("symbol"))[0]
    ][:15]
    ganadoras_24h = ganadoras_24h_top15[:10]
    syms_ganadoras_binance = {x["symbol"] for x in ganadoras_24h_top15}

    base_excel = ctx.get("base_excel", {})
    bench_ob, bench_app = _calcular_bench_ob_y_app(base_excel)
    ctx["bench_ob"] = bench_ob
    ctx["bench_app"] = bench_app

    df_traz = base_excel.get("trazabilidad", pd.DataFrame())
    df_rk = base_excel.get("ranking", pd.DataFrame())
    freq_map = base_excel.get("freq_por_moneda", {})

    traz_lookup = {}
    col_mon_traz = _buscar_columna(df_traz, ("Moneda", "Ticker", "Symbol"))
    if not df_traz.empty and col_mon_traz:
        for _, row in df_traz.iterrows():
            _, tk = _normalizar_sym_base(row.get(col_mon_traz))
            if tk:
                d = traz_lookup.setdefault(tk, {})
                d["apariciones"] = _a_int_seguro(row.get("Apariciones"), 0)
                d["color_actual"] = str(row.get("Color Actual") or "")
                d["escalo_color"] = str(row.get("Escaló Color") or "")
                d["pos_rango_pct"] = _normalizar_ratio_0_1(row.get("Pos. Rango %"), 0.5)
                d["estructura_actual"] = str(row.get("Estructura Actual") or "")
                d["prob_rebote_pct"] = _normalizar_ratio_0_1(row.get("Prob. Rebote %"), 0.5)

    col_mon_rk = _buscar_columna(df_rk, ("Moneda", "Ticker", "Symbol"))
    if not df_rk.empty and col_mon_rk:
        for _, row in df_rk.iterrows():
            _, tk = _normalizar_sym_base(row.get(col_mon_rk))
            if tk:
                d = traz_lookup.setdefault(tk, {})
                d["ganadoras_hist"] = _a_int_seguro(row.get("Ganadoras"), 0)
                d["repeticiones_hist"] = _a_int_seguro(row.get("Repeticiones"), 0)

    syms_a_evaluar = [sym for sym in reg.keys() if sym in mapa_mkt]
    log.info(f"Analizando velas 1D/1H/15M y Order Book en vivo de {len(syms_a_evaluar)} monedas del historial...")
    resultados_tec = {}
    if syms_a_evaluar:
        with ThreadPoolExecutor(max_workers=12) as pool:
            fut_map = {pool.submit(analizar_tecnico_pre_explosion, ctx["session"], sym): sym for sym in syms_a_evaluar}
            for fut in as_completed(fut_map):
                sym_f = fut_map[fut]
                try:
                    resultados_tec[sym_f] = fut.result()
                except Exception:
                    resultados_tec[sym_f] = {"ok": False, "score_tecnico": 0, "gatillo_15m": False, "acomodo_parcial_15m": False, "motivo_15m": ""}

    alertas_disparo = []
    alertas_gatillo_15m = []
    alertas_pre_limit = []
    invalidadas_ciclo = []
    activas_ranking = []

    for sym, info in list(reg.items()):
        mkt = mapa_mkt.get(sym)
        if not mkt:
            continue
        tk = str(info.get("ticker") or sym[:-4]).upper()
        p_ini = _a_float_seguro(info.get("precio_verde"), 0.0)
        p_act = _a_float_seguro(mkt.get("precio_f"), 0.0)
        if p_ini <= 0:
            info["precio_verde"] = p_act
            p_ini = p_act

        retorno_real = round(((p_act - p_ini) / p_ini) * 100, 2) if p_ini > 0 else 0.0
        pct_24h = round(_a_float_seguro(mkt.get("pct_24h"), 0.0), 2)
        max_sub_prev = _a_float_seguro(info.get("max_subida_pct") or info.get("subida_real_pct"), 0.0)
        max_sub_actual = max(max_sub_prev, retorno_real)

        f_verde = _parsear_fecha(info.get("fecha_verde", fecha_hoy))
        dias_trans = max(0, (hoy_dt - f_verde).days)
        estado_prev = str(info.get("estado") or "PENDIENTE").upper()

        info["ticker"] = tk
        info["precio_actual"] = p_act
        info["retorno_actual_pct"] = retorno_real
        info["max_subida_pct"] = round(max_sub_actual, 2)
        info["subida_real_pct"] = retorno_real
        info["subida_24h_dia_pct"] = pct_24h
        info["vol_24h_m"] = round(_a_float_seguro(mkt.get("vol_total"), 0.0) / 1e6, 2)
        info["dias_desde_verde"] = dias_trans
        info["reciente_cazador"] = sym in ultimas_cazador

        ya_exploto_binance = (sym in syms_ganadoras_binance) or (pct_24h >= UMBRAL_EXPLOSION_24H_PCT)
        cumplio_objetivo = (retorno_real >= UMBRAL_GANADORA_PCT) or (max_sub_actual >= UMBRAL_GANADORA_PCT) or ya_exploto_binance

        if cumplio_objetivo:
            info["estado"] = "GANADORA"
            if estado_prev != "GANADORA":
                info["fecha_ganadora"] = fecha_hoy
                info["ts_ganadora"] = ts_now
                info["precio_ganadora"] = p_act
                info["dias_demora"] = dias_trans
                alertas_disparo.append({
                    "ticker": tk,
                    "symbol": sym,
                    "p_ini": p_ini,
                    "p_act": p_act,
                    "subida_acum": max(retorno_real, pct_24h),
                    "pct_24h": pct_24h,
                    "dias": dias_trans,
                    "ruta": info.get("ruta_colores_txt", "🟢->🟡->🔴"),
                })
        elif estado_prev in ("INVALIDADA", "EXPIRADA") and retorno_real > UMBRAL_STOP_INVALIDACION_PCT:
            info["estado"] = "PENDIENTE"
        elif retorno_real <= UMBRAL_STOP_INVALIDACION_PCT:
            info["estado"] = "INVALIDADA"
            invalidadas_ciclo.append({
                "ticker": tk,
                "symbol": sym,
                "retorno_pct": retorno_real,
                "precio_verde": p_ini,
                "precio_actual": p_act,
            })
        elif dias_trans > VENTANA_MADURACION_DIAS and estado_prev == "PENDIENTE":
            info["estado"] = "EXPIRADA"
        else:
            info["estado"] = "PENDIENTE"

        t_info = traz_lookup.get(tk, {})
        f_info = freq_map.get(tk, {})
        app_val = _a_int_seguro(t_info.get("apariciones"), 0)
        if app_val <= 0:
            app_val = _a_int_seguro(f_info.get("senales_hist") or info.get("apariciones_total") or info.get("recurrencia_cazador"), 1)
        app_int = max(1, app_val, _a_int_seguro(info.get("apariciones_total"), 1))

        gan_val = _a_int_seguro(t_info.get("ganadoras_hist"), 0)
        gan_int = max(gan_val, _a_int_seguro(info.get("ganadoras_hist"), 0), 1 if str(info.get("estado")).upper() == "GANADORA" else 0)

        rep_val = _a_int_seguro(t_info.get("repeticiones_hist"), 0)
        rep_int = max(1, rep_val if rep_val > 0 else app_int)
        conv_calc = round((gan_int / rep_int) * 100.0, 2) if rep_int > 0 else 0.0

        pos_r = _normalizar_ratio_0_1(t_info.get("pos_rango_pct"), _a_float_seguro(mkt.get("pos_rango_24h"), 0.50))

        escalo = str(info.get("escalo_color") or t_info.get("escalo_color") or "")
        if "(AUTO)" in escalo.upper():
            escalo = ""
        estructura = str(info.get("estructura_actual") or t_info.get("estructura_actual") or "")
        if not estructura:
            estructura = "Suelo / Base 1d" if pos_r <= 0.35 else "LATERALIZANDO EN PISO"

        prob_ia_e1 = _normalizar_pct_100(info.get("prob_ia_e1") or info.get("blindaje_e1"), 75.0)
        prob_reb = _normalizar_ratio_0_1(t_info.get("prob_rebote_pct"), 0.5)
        if prob_reb == 0.5:
            prob_reb = _estimar_prob_rebote_real(app_int, gan_int, pos_r, estructura, escalo, prob_ia_e1)

        info["apariciones_total"] = app_int
        info["ganadoras_hist"] = gan_int
        info["conv_calculada_pct"] = conv_calc
        info["prob_rebote_pct"] = round(prob_reb, 3)
        info["pos_rango_pct"] = round(pos_r, 3)
        info["estructura_actual"] = estructura

        tec = resultados_tec.get(sym, {"ok": False})
        if tec.get("ok"):
            info["score_tecnico"] = tec["score_tecnico"]
            info["rsi_1h"] = tec["rsi_1h"]
            info["vol_surge"] = tec["vol_surge"]
            info["ob_ratio_live"] = tec["ob_ratio_live"]
            info["estructura_1d"] = tec["estructura_1d"]
            info["gatillo_15m"] = bool(tec.get("gatillo_15m", False))
            info["acomodo_parcial_15m"] = bool(tec.get("acomodo_parcial_15m", False))
            info["macd_alcista_15m"] = bool(tec.get("macd_alcista_15m", False))
            info["motivo_15m"] = str(tec.get("motivo_15m") or "")
            info["spread_ma_pct"] = _a_float_seguro(tec.get("spread_ma_pct"), 9.99)
            info["vol_ratio_15m"] = _a_float_seguro(tec.get("vol_ratio_15m"), 1.0)
        else:
            info["score_tecnico"] = _a_float_seguro(info.get("score_tecnico"), 55.0)
            info["rsi_1h"] = _a_float_seguro(info.get("rsi_1h"), 50.0)
            info["vol_surge"] = _a_float_seguro(info.get("vol_surge"), 1.0)
            info["ob_ratio_live"] = _a_float_seguro(info.get("ob_ratio_e1"), 1.0)
            info["estructura_1d"] = estructura
            info["gatillo_15m"] = False
            info["acomodo_parcial_15m"] = False
            info["macd_alcista_15m"] = False
            info["motivo_15m"] = ""
            info["spread_ma_pct"] = 9.99
            info["vol_ratio_15m"] = 1.0

        ob_real = _a_float_seguro(info.get("ob_ratio_live") or info.get("ob_ratio_e1"), 1.0)
        info["ob_ratio_real"] = ob_real
        vol_surge = _a_float_seguro(info["vol_surge"], 1.0)
        score_tec = _a_float_seguro(info["score_tecnico"], 55.0)
        vol_m = _a_float_seguro(info["vol_24h_m"], 0.0)
        horas_rojo_act = 0.0

        if info.get("estado") == "PENDIENTE" and pct_24h < MAX_VAR_24H_ANTES_EXPLOSION:
            color_actual = str(info.get("color_actual") or "VERDE").upper()
            if "ROJ" in color_actual and info.get("ts_rojo"):
                dt_rojo = _parsear_ts_art(info["ts_rojo"], dt_now)
                horas_rojo_act = round((dt_now - dt_rojo).total_seconds() / 3600.0, 1)
                if horas_rojo_act > MAX_HORAS_EN_ROJO_SIN_DETONAR and not info["gatillo_15m"]:
                    _registrar_transicion_color(info, "AMARILLO", ts_now)
                    color_actual = "AMARILLO"

            if "VERD" in color_actual and app_int >= 3 and (ob_real >= 1.25 or prob_reb >= 0.65):
                _registrar_transicion_color(info, "AMARILLO", ts_now)
                color_actual = "AMARILLO"

            if ("AMARILL" in color_actual or "ROJ" in color_actual) and (
                info["gatillo_15m"]
                or info["acomodo_parcial_15m"]
                or (vol_surge >= 1.25 and ob_real >= 1.25 and 33.0 <= _a_float_seguro(info["rsi_1h"], 50.0) <= 68.0)
                or (pos_r <= 0.15 and app_int >= 12 and ob_real >= 1.35)
            ):
                _registrar_transicion_color(info, "ROJO", ts_now)

        info["horas_en_rojo"] = horas_rojo_act

        chk = _evaluar_checklist_3_niveles(info)
        info["checklist_pts"] = chk["pts"]
        info["checklist_nivel"] = chk["nivel"]
        info["checklist_ref"] = chk["ref"]
        info["catalogo_historico"] = _catalogar_fila(info)

        prec_info = _evaluar_precision_trader_roja(info, bench_ob=bench_ob, bench_app=bench_app)
        info.update(prec_info)

        if info.get("estado") == "PENDIENTE" and pct_24h < MAX_VAR_24H_ANTES_EXPLOSION:
            if info.get("todos_gatillos_ok"):
                ult_alerta_15m = _parsear_ts_art(info.get("ts_alerta_15m"), dt_now - timedelta(hours=5))
                if (dt_now - ult_alerta_15m).total_seconds() >= 5400:
                    info["ts_alerta_15m"] = ts_now
                    alertas_gatillo_15m.append(dict(info))
            elif info.get("pre_limit_ok") and "ROJ" in str(info.get("color_actual")).upper():
                ult_alerta_lim = _parsear_ts_art(info.get("ts_alerta_limit"), dt_now - timedelta(hours=8))
                if (dt_now - ult_alerta_lim).total_seconds() >= 14400:
                    info["ts_alerta_limit"] = ts_now
                    alertas_pre_limit.append(dict(info))

        # 1) Score VERDE / GRADUADAS CAZADOR
        p_verde = 32.0
        if info.get("prioridad_etapa2_hoy"):
            p_verde += 28.0
        elif info.get("graduada_90") or prob_ia_e1 >= UMBRAL_GRADUACION_E1:
            p_verde += 22.0
        if info.get("reciente_cazador"):
            p_verde += 14.0
        if dias_trans <= 2:
            p_verde += 12.0
        elif dias_trans <= 5:
            p_verde += 6.0
        if "SUELO" in info["estructura_1d"].upper() or "BASE" in info["estructura_1d"].upper():
            p_verde += 6.0
        if -4.0 <= retorno_real <= MAX_SUBIDA_VERDE_BLOQUE_VERDE:
            p_verde += 6.0
        elif retorno_real > MAX_SUBIDA_VERDE_BLOQUE_VERDE:
            p_verde -= 30.0
        info["prioridad_verde_pct"] = int(max(10, min(99, round(p_verde))))

        # 2) Score AMARILLO
        p_resorte = (prob_reb * 55.0) + min(18.0, app_int * 1.1)
        if gan_int >= 1:
            p_resorte += min(10.0, 4.0 + gan_int * 2.0)
        if ob_real >= 1.25:
            p_resorte += min(12.0, (ob_real - 1.0) * 14.0)
        if "SÍ" in str(info.get("escalo_color") or "").upper() or "🚀" in str(info.get("escalo_color") or ""):
            p_resorte += 6.0
        if retorno_real > MAX_SUBIDA_VERDE_BLOQUE_AMARILLO or pct_24h > MAX_SUBIDA_24H_BLOQUE_AMARILLO:
            p_resorte -= 30.0
        info["evolucion_resorte_pct"] = int(max(15, min(97, round(p_resorte))))

        # 3) Score ROJO
        p_rojo = (score_tec * 0.40) + (prob_ia_e1 * 0.24) + (prob_reb * 16.0)
        if "ROJ" in str(info.get("color_actual")).upper():
            p_rojo += 8.0
        if info.get("gatillo_15m"):
            p_rojo += 14.0
        elif info.get("acomodo_parcial_15m"):
            p_rojo += 7.0
        if vol_surge >= 1.35:
            p_rojo += 8.0
        elif vol_surge >= 1.15:
            p_rojo += 4.0
        if ob_real >= 1.35:
            p_rojo += 6.0
        if vol_m >= 1.5:
            p_rojo += 3.0
        if not info.get("gatillo_15m") and (retorno_real > MAX_SUBIDA_VERDE_BLOQUE_ROJO or pct_24h > MAX_SUBIDA_24H_BLOQUE_ROJO):
            p_rojo -= 28.0
        info["prob_rojo_pct"] = int(max(15, min(99, round(p_rojo))))

        activas_ranking.append(info)

    lista_dia = []
    for g in ganadoras_24h:
        sym = g["symbol"]
        lista_dia.append({
            "symbol": sym,
            "ticker": g["base"],
            "precio": g["precio_f"],
            "subida_24h_pct": round(g["pct_24h"], 2),
            "detectada_previa": sym in reg,
            "es_oro": bool(reg.get(sym, {}).get("es_oro", False)),
        })
    data.setdefault("dias", {})[fecha_hoy] = lista_dia

    activas_ranking.sort(
        key=lambda x: (
            x.get("estado") == "PENDIENTE",
            x.get("gatillo_15m", False),
            x.get("prob_rojo_pct", 0),
            x.get("checklist_pts", 0),
        ),
        reverse=True,
    )

    rojas_precision = [
        c for c in activas_ranking
        if c.get("estado") == "PENDIENTE"
        and "ROJ" in str(c.get("color_actual") or "").upper()
        and _a_float_seguro(c.get("subida_24h_dia_pct"), 0.0) < MAX_VAR_24H_ANTES_EXPLOSION
        and c.get("symbol") not in syms_ganadoras_binance
    ]
    rojas_precision.sort(
        key=lambda x: (
            x.get("todos_gatillos_ok", False),
            x.get("pts_precision", 0),
            x.get("pre_limit_ok", False),
            x.get("ob_ratio_real", 0),
            -x.get("spread_ma_pct", 99.0),
        ),
        reverse=True,
    )

    top_10_potencial, top_5_operar = construir_embudo_top10_top5(activas_ranking, rojas_precision)
    top_rojo = list(top_5_operar)
    syms_rojo = {x["symbol"] for x in top_rojo}

    cand_verde = [
        c for c in activas_ranking
        if c.get("estado") == "PENDIENTE"
        and c.get("symbol") not in syms_ganadoras_binance
        and _a_float_seguro(c.get("subida_24h_dia_pct"), 0.0) < MAX_VAR_24H_ANTES_EXPLOSION
        and _a_float_seguro(c.get("vol_24h_m"), 0.0) >= MIN_VOLUMEN_24H_MILLONES
        and (
            bool(c.get("prioridad_etapa2_hoy"))
            or (
                (c.get("graduada_90") or c.get("reciente_cazador"))
                and _a_int_seguro(c.get("dias_desde_verde"), 99) <= 2
            )
            or (
                "VERD" in str(c.get("color_actual")).upper()
                and "DESCARTAR" not in str(c.get("checklist_nivel") or "").upper()
            )
        )
    ]
    top_verde = sorted(
        cand_verde,
        key=lambda x: (
            bool(x.get("prioridad_etapa2_hoy")),
            bool(x.get("graduada_90")),
            bool(x.get("reciente_cazador")),
            _normalizar_pct_100(x.get("prob_ia_e1"), 0.0),
            x.get("prioridad_verde_pct", 0),
            x.get("vol_24h_m", 0.0),
        ),
        reverse=True,
    )[:5]
    syms_verde = {x["symbol"] for x in top_verde}

    cand_amarillo = [
        c for c in activas_ranking
        if c.get("estado") == "PENDIENTE"
        and c.get("symbol") not in (syms_rojo | syms_verde | syms_ganadoras_binance)
        and "AMARILL" in str(c.get("color_actual")).upper()
        and _a_int_seguro(c.get("checklist_pts"), 0) >= 3
        and "DESCARTAR" not in str(c.get("checklist_nivel") or "").upper()
        and _a_float_seguro(c.get("vol_24h_m"), 0.0) >= MIN_VOLUMEN_24H_MILLONES
        and _a_int_seguro(c.get("apariciones_total"), 0) >= 2
        and _a_float_seguro(c.get("retorno_actual_pct"), 0.0) <= MAX_SUBIDA_VERDE_BLOQUE_AMARILLO
        and _a_float_seguro(c.get("subida_24h_dia_pct"), 0.0) <= MAX_SUBIDA_24H_BLOQUE_AMARILLO
        and _a_float_seguro(c.get("subida_24h_dia_pct"), 0.0) >= MIN_VAR_24H_OPERABLE
    ]
    if not cand_amarillo:
        cand_amarillo = [
            c for c in activas_ranking
            if c.get("estado") == "PENDIENTE"
            and c.get("symbol") not in (syms_rojo | syms_verde | syms_ganadoras_binance)
            and "AMARILL" in str(c.get("color_actual")).upper()
            and _a_int_seguro(c.get("checklist_pts"), 0) >= 3
            and "DESCARTAR" not in str(c.get("checklist_nivel") or "").upper()
        ]
    top_amarillo = sorted(
        cand_amarillo,
        key=lambda x: (x.get("evolucion_resorte_pct", 0), x.get("checklist_pts", 0), x.get("apariciones_total", 0)),
        reverse=True,
    )[:5]

    autopsia_ganadoras = _construir_autopsia_ganadoras(ganadoras_24h_top15, reg, ctx.get("puente_cazador", {}), traz_lookup)

    ctx["perdedoras"] = perdedoras
    ctx["ganadoras_24h"] = ganadoras_24h
    ctx["autopsia_ganadoras"] = autopsia_ganadoras
    ctx["activas_ranking"] = activas_ranking
    ctx["rojas_precision"] = rojas_precision
    ctx["alertas_disparo"] = alertas_disparo
    ctx["alertas_gatillo_15m"] = alertas_gatillo_15m
    ctx["alertas_pre_limit"] = alertas_pre_limit
    ctx["invalidadas_ciclo"] = invalidadas_ciclo
    ctx["top_verde"] = top_verde
    ctx["top_amarillo"] = top_amarillo
    ctx["top_rojo"] = top_rojo
    ctx["top_10_potencial"] = top_10_potencial
    ctx["top_5_operar"] = top_5_operar
    return ctx

def paso_4_dictamen_ia(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 4/6] Generando dictamen IA y JSON contrato para Cazador, Matriz Central y Ganadoras...")
    activas = ctx.get("activas_ranking", [])
    perdedoras = ctx.get("perdedoras", [])
    ganadoras_24h = ctx.get("ganadoras_24h", [])
    top_verde = ctx.get("top_verde", [])
    top_amarillo = ctx.get("top_amarillo", [])
    top_rojo = ctx.get("top_rojo", [])
    top_10_potencial = ctx.get("top_10_potencial", [])
    top_5_operar = ctx.get("top_5_operar", [])
    rojas_prec = ctx.get("rojas_precision", [])
    top_pre = top_5_operar or top_rojo or top_10_potencial[:5]

    rebotes_perd = [p["base"] for p in perdedoras if p.get("estado_perd") == "ZONA DE PISO / REBOTE"]
    caidas_libres = [p["base"] for p in perdedoras if p.get("estado_perd") == "CAÍDA LIBRE"]
    dictamen = (
        f"Universo: {len(activas)} Spot | Rojas activas antes de explosión: {len(rojas_prec)} | "
        f"Más cerca de disparo: {', '.join(x.get('ticker', '') for x in rojas_prec[:4]) or '-'}."
    )
    if GEMINI_API_KEY and genai is not None and rojas_prec:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            lineas_resumen = [
                f"- {x.get('ticker')}: prec={x.get('precision_pct', 0)}% ({x.get('pts_precision', 0)}/6), ob={x.get('ob_ratio_real', 1.0)}x, "
                f"rsi1h={x.get('rsi_1h', 50)}, spread15m={x.get('spread_ma_pct', 0)}%, falta='{x.get('que_falta_txt', '')}'"
                for x in rojas_prec[:6]
            ]
            prompt = (
                "Analista cuantitativo Binance Spot. Resume en 2 líneas qué monedas en etapa ROJA ya tienen "
                "acumulación de ganadoras y qué condición técnica exacta les falta para disparar:\n"
                + "\n".join(lineas_resumen)
            )
            for mod in MODELOS_GEMINI:
                try:
                    res = client.models.generate_content(model=mod, contents=prompt)
                    if res and res.text:
                        dictamen = " ".join(res.text.strip().splitlines())[:240]
                        break
                except Exception:
                    continue
        except Exception as e:
            log.warning(f"Fallback Gemini Pre-Explosión: {e}")

    reporte = {
        "actualizado_art": _extraer_dt_art(ctx).strftime("%Y-%m-%d %H:%M:%S ART"),
        "total_en_registro": len(activas),
        "total_activas": len(activas),
        "ganadoras_hoy": len(ganadoras_24h),
        "diagnostico_ia": dictamen,
        "top_10_potencial": top_10_potencial,
        "top_5_operar": top_5_operar,
        "top_verde": top_verde,
        "top_amarillo": top_amarillo,
        "top_rojo": top_rojo,
        "rojas_precision": rojas_prec[:30],
        "top_pre_explosion": top_pre,
        "autopsia_ganadoras": ctx.get("autopsia_ganadoras", []),
        "perdedoras_vigiladas": perdedoras[:7],
        "alertas_disparo_registro": ctx.get("alertas_disparo", []),
        "ganadoras_confirmadas_e2": ctx.get("alertas_disparo", []),
        "rojas_en_gatillo": ctx.get("alertas_gatillo_15m", []),
        "pre_limit_candidatas": ctx.get("alertas_pre_limit", []),
        "invalidadas_e2": ctx.get("invalidadas_ciclo", []),
        "alertas_gatillo_15m": ctx.get("alertas_gatillo_15m", []),
        "alertas_pre_limit": ctx.get("alertas_pre_limit", []),
        "perdedoras_piso_rebote": rebotes_perd[:4],
        "perdedoras_caida_libre": caidas_libres[:4],
    }
    try:
        with open(HISTORIAL_GANADORAS_FILE, "w", encoding="utf-8") as f:
            json.dump(ctx["data_ganadoras"], f, ensure_ascii=False, indent=2)
        with open(REPORTE_IA_PRE_FILE, "w", encoding="utf-8") as f:
            json.dump(reporte, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error guardando JSONs de Pre-Explosión: {e}")
    ctx["reporte_pre"] = reporte
    return ctx

# ==============================================================================
# 6. GENERACIÓN DE EXCEL UNIFICADO (PESTAÑAS 0, 7, 8, 9, 10, 11, 12, 13)
# ==============================================================================
def _poblar_hoja_top_operativo(wb: openpyxl.Workbook, nombre_hoja: str, pos_idx, ctx: dict, ts_txt: str, styles: dict) -> None:
    if nombre_hoja in wb.sheetnames:
        del wb[nombre_hoja]

    ws = wb.create_sheet(nombre_hoja, pos_idx) if pos_idx is not None else wb.create_sheet(nombre_hoja)
    ws.views.sheetView[0].showGridLines = True
    ws.sheet_properties.tabColor = "DC2626"

    fill_banner = styles["fill_banner"]
    fill_sub = styles["fill_sub"]
    fill_hdr = styles["fill_hdr"]
    fill_top5 = PatternFill("solid", fgColor="FEE2E2")
    fill_top10 = PatternFill("solid", fgColor="FEF3C7")

    font_banner = styles["font_banner"]
    font_sub = styles["font_sub"]
    font_hdr = styles["font_hdr"]
    font_body = styles["font_body"]
    font_bold = styles["font_bold"]
    border = styles["border"]

    headers = [
        "Rank Top 10", "Rank Top 5", "Moneda", "Ruta Colores", "Estado Embudo",
        "Señal Gatillo 15m (MA+MACD)", "Precisión (%)", "Prob. Rojo (%)", "Prob. IA E1 (%)",
        "Precio Entrada ($)", "Stop Sugerido (-3.5%)", "TP1 Mediana (+15.5%)",
        "Var 24h (%)", "RSI 1h", "Vol Surge", "OB Ratio Vivo", "Estructura 1D", "Ventana Similitud"
    ]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = f"PRE-EXPLOSIÓN • EMBUDO TOP 10 POTENCIAL -> TOP 5 ROJAS DE PRECISIÓN ({ts_txt})"
    ws["A1"].fill, ws["A1"].font = fill_banner, font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    ws["A2"] = f"Universo auditado: {len(ctx.get('activas_ranking', []))} monedas Spot en vivo | Solo monedas antes de explosión (Var 24h < +12%)."
    ws["A2"].fill, ws["A2"].font = fill_sub, font_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[4].height = 24
    for ci, h in enumerate(headers, 1):
        c = ws.cell(4, ci, h)
        c.fill, c.font, c.border = fill_hdr, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    top_10 = ctx.get("top_10_potencial", [])
    top_10_ord = sorted(top_10, key=lambda x: (x.get("rank_top5", 0) == 0, x.get("rank_top5", 99), x.get("rank_top10", 99)))

    for idx, it in enumerate(top_10_ord, 5):
        ws.row_dimensions[idx].height = 21
        es_top5 = _a_int_seguro(it.get("rank_top5"), 0) > 0
        row_fl = fill_top5 if es_top5 else fill_top10

        ws.cell(idx, 1, _a_int_seguro(it.get("rank_top10"), idx - 4))
        ws.cell(idx, 2, _a_int_seguro(it.get("rank_top5"), 0) if es_top5 else "-")
        ws.cell(idx, 3, it.get("ticker"))
        ws.cell(idx, 4, it.get("ruta_colores_txt", "🟢->🟡->🔴"))
        ws.cell(idx, 5, it.get("estado_embudo", ""))
        ws.cell(idx, 6, it.get("que_falta_txt") or it.get("motivo_15m", ""))
        ws.cell(idx, 7, _a_int_seguro(it.get("precision_pct"), _a_int_seguro(it.get("score_potencial_99"), 0)))
        ws.cell(idx, 8, _a_int_seguro(it.get("prob_rojo_pct"), 0))
        ws.cell(idx, 9, _normalizar_pct_100(it.get("prob_ia_e1"), 0.0))
        c_ent = ws.cell(idx, 10, _a_float_seguro(it.get("precio_entrada_sug"), 0.0))
        c_stp = ws.cell(idx, 11, _a_float_seguro(it.get("stop_loss_sug"), 0.0))
        c_tp1 = ws.cell(idx, 12, _a_float_seguro(it.get("tp1_sug"), 0.0))
        c_v24 = ws.cell(idx, 13, round(_a_float_seguro(it.get("subida_24h_dia_pct"), 0.0) / 100.0, 4))
        ws.cell(idx, 14, _a_float_seguro(it.get("rsi_1h"), 50.0))
        ws.cell(idx, 15, _a_float_seguro(it.get("vol_surge"), 1.0))
        ws.cell(idx, 16, _a_float_seguro(it.get("ob_ratio_real"), 1.0))
        ws.cell(idx, 17, it.get("estructura_1d", "Suelo / Base 1d"))
        ws.cell(idx, 18, it.get("ventana_tiempo_est", "2-4 días"))

        c_ent.number_format = "$#,##0.00000"
        c_stp.number_format = "$#,##0.00000"
        c_tp1.number_format = "$#,##0.00000"
        c_v24.number_format = "+0.00%;-0.00%;0.00%"

        for ci in range(1, len(headers) + 1):
            cell = ws.cell(idx, ci)
            cell.fill = row_fl
            cell.font = font_bold if ci in (1, 2, 3, 5, 6, 7) else font_body
            cell.border = border
            if ci in (1, 2, 4, 7, 8, 9, 14, 15, 16):
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "D5"
    if top_10_ord:
        ws.auto_filter.ref = f"A4:R{4 + len(top_10_ord)}"

    for ci in range(1, len(headers) + 1):
        ltr = get_column_letter(ci)
        ws.column_dimensions[ltr].width = 40 if ci == 6 else (32 if ci == 5 else (18 if ci in (4, 17, 18) else 14))

def _poblar_hoja_7_auditoria_estados(wb: openpyxl.Workbook, nombre_hoja: str, ctx: dict, ts_txt: str, styles: dict) -> dict:
    if nombre_hoja in wb.sheetnames:
        del wb[nombre_hoja]

    ws = wb.create_sheet(nombre_hoja)
    ws.views.sheetView[0].showGridLines = True
    ws.sheet_properties.tabColor = "0284C7"

    fill_banner = styles["fill_banner"]
    fill_sub = styles["fill_sub"]
    fill_hdr = styles["fill_hdr"]
    fill_win = styles["fill_win"]
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_tot = PatternFill("solid", fgColor="E2E8F0")

    font_banner = styles["font_banner"]
    font_sub = styles["font_sub"]
    font_hdr = styles["font_hdr"]
    font_body = styles["font_body"]
    font_bold = styles["font_bold"]
    border = styles["border"]

    activas = ctx.get("activas_ranking", [])
    stats = {
        "VERDE": {"total": 0, "ganadoras": 0, "pendientes": 0, "invalidadas": 0, "expiradas": 0, "rets": []},
        "AMARILLO": {"total": 0, "ganadoras": 0, "pendientes": 0, "invalidadas": 0, "expiradas": 0, "rets": []},
        "ROJO": {"total": 0, "ganadoras": 0, "pendientes": 0, "invalidadas": 0, "expiradas": 0, "rets": []},
    }

    for it in activas:
        col_k = str(it.get("color_actual") or "VERDE").upper()
        if "ROJ" in col_k:
            col_k = "ROJO"
        elif "AMARILL" in col_k:
            col_k = "AMARILLO"
        else:
            col_k = "VERDE"

        est = str(it.get("estado") or "PENDIENTE").upper()
        gan_hist = _a_int_seguro(it.get("ganadoras_hist"), 0)
        max_sub = _a_float_seguro(it.get("max_subida_pct"), 0.0)
        ret_v = _a_float_seguro(it.get("retorno_actual_pct"), 0.0)

        es_ganadora_real = (est == "GANADORA") or (gan_hist >= 1) or (max_sub >= UMBRAL_GANADORA_PCT)

        stats[col_k]["total"] += 1
        stats[col_k]["rets"].append(ret_v)
        if es_ganadora_real:
            stats[col_k]["ganadoras"] += 1
        if est == "PENDIENTE":
            stats[col_k]["pendientes"] += 1
        elif est == "INVALIDADA":
            stats[col_k]["invalidadas"] += 1
        elif est == "EXPIRADA":
            stats[col_k]["expiradas"] += 1

    headers_res = [
        "Color Semáforo", "Monedas Auditadas", "Con Cierre Ganador (+8%)",
        "Efectividad Real %", "Activas (PENDIENTE)", "Invalidadas (<-7.0%)",
        "Expiradas (>30d)", "Retorno Promedio (%)"
    ]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers_res))
    ws["A1"] = f"AUDITORÍA DE ESTADOS, ROTACIÓN Y EFECTIVIDAD POR SEMÁFORO ({ts_txt})"
    ws["A1"].fill, ws["A1"].font = fill_banner, font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers_res))
    ws["A2"] = f"Base única consolidada: {len(activas)} monedas Spot activas en Binance (alimenta el cuadro resumen de 8_RESUMEN_VER_AMA_ROJ)."
    ws["A2"].fill, ws["A2"].font = fill_sub, font_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[4].height = 24
    for ci, h in enumerate(headers_res, 1):
        c = ws.cell(4, ci, h)
        c.fill, c.font, c.border = fill_hdr, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx_r, (lbl, key_c) in enumerate([
        ("🟢 VERDE (Entrada)", "VERDE"),
        ("🟡 AMARILLO (Resorte)", "AMARILLO"),
        ("🔴 ROJO (Disparo)", "ROJO"),
    ], 5):
        ws.row_dimensions[idx_r].height = 21
        st = stats[key_c]
        prom_ret = round((sum(st["rets"]) / len(st["rets"])) / 100.0, 4) if st["rets"] else 0.0
        ws.cell(idx_r, 1, lbl)
        ws.cell(idx_r, 2, st["total"])
        ws.cell(idx_r, 3, st["ganadoras"])
        c_ef = ws.cell(idx_r, 4, f"=IF(B{idx_r}>0,C{idx_r}/B{idx_r},0)")
        ws.cell(idx_r, 5, st["pendientes"])
        ws.cell(idx_r, 6, st["invalidadas"])
        ws.cell(idx_r, 7, st["expiradas"])
        c_pr = ws.cell(idx_r, 8, prom_ret)

        c_ef.number_format = "0.0%"
        c_pr.number_format = "+0.00%;-0.00%;0.00%"
        for ci in range(1, len(headers_res) + 1):
            cell = ws.cell(idx_r, ci)
            cell.font = font_bold if ci in (1, 2, 3, 4) else font_body
            cell.border = border
            if ci >= 2:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[8].height = 22
    ws.cell(8, 1, "TOTAL UNIVERSO AUDITADO")
    ws.cell(8, 2, "=SUM(B5:B7)")
    ws.cell(8, 3, "=SUM(C5:C7)")
    c_eft = ws.cell(8, 4, "=IF(B8>0,C8/B8,0)")
    ws.cell(8, 5, "=SUM(E5:E7)")
    ws.cell(8, 6, "=SUM(F5:F7)")
    ws.cell(8, 7, "=SUM(G5:G7)")
    c_prt = ws.cell(8, 8, "=AVERAGE(H5:H7)")
    c_eft.number_format = "0.0%"
    c_prt.number_format = "+0.00%;-0.00%;0.00%"
    for ci in range(1, len(headers_res) + 1):
        cell = ws.cell(8, ci)
        cell.fill = fill_tot
        cell.font = font_bold
        cell.border = border
        if ci >= 2:
            cell.alignment = Alignment(horizontal="center", vertical="center")

    headers_det = [
        "Rank", "Moneda", "Semáforo Actual", "Estado Auditoría", "Ruta Colores",
        "Retorno Actual (%)", "Máx. Subida (%)", "Ganadoras Hist."
    ]
    ws.row_dimensions[10].height = 24
    for ci, h in enumerate(headers_det, 1):
        c = ws.cell(10, ci, h)
        c.fill, c.font, c.border = fill_hdr, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx_d, it in enumerate(activas, 11):
        ws.row_dimensions[idx_d].height = 19
        est_s = str(it.get("estado") or "PENDIENTE")
        fl_d = fill_win if est_s == "GANADORA" else (fill_zebra if idx_d % 2 == 0 else PatternFill(fill_type=None))
        ws.cell(idx_d, 1, idx_d - 10)
        ws.cell(idx_d, 2, it.get("ticker"))
        ws.cell(idx_d, 3, str(it.get("color_actual") or "VERDE").upper())
        ws.cell(idx_d, 4, est_s)
        ws.cell(idx_d, 5, it.get("ruta_colores_txt", "🟢"))
        c_r1 = ws.cell(idx_d, 6, round(_a_float_seguro(it.get("retorno_actual_pct"), 0.0) / 100.0, 4))
        c_r2 = ws.cell(idx_d, 7, round(_a_float_seguro(it.get("max_subida_pct"), 0.0) / 100.0, 4))
        ws.cell(idx_d, 8, _a_int_seguro(it.get("ganadoras_hist"), 0))
        c_r1.number_format = "+0.00%;-0.00%;0.00%"
        c_r2.number_format = "+0.00%;-0.00%;0.00%"
        for ci in range(1, len(headers_det) + 1):
            cell = ws.cell(idx_d, ci)
            if fl_d.fill_type:
                cell.fill = fl_d
            cell.font = font_bold if ci in (2, 4) else font_body
            cell.border = border
            if ci in (1, 3, 4, 5, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "C11"
    for ci in range(1, len(headers_res) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 26 if ci in (1, 3, 4) else 18

    return stats

def _poblar_hoja_checklist_3_niveles(wb: openpyxl.Workbook, nombre_hoja: str, ctx: dict, ts_txt: str, styles: dict) -> None:
    if nombre_hoja in wb.sheetnames:
        del wb[nombre_hoja]

    ws = wb.create_sheet(nombre_hoja)
    ws.views.sheetView[0].showGridLines = True

    fill_banner = styles["fill_banner"]
    fill_sub = styles["fill_sub"]
    fill_hdr = styles["fill_hdr"]
    fill_alta = PatternFill("solid", fgColor="DCFCE7")
    fill_radar = PatternFill("solid", fgColor="FEF9C3")
    fill_no = PatternFill("solid", fgColor="FEE2E2")
    fill_card = PatternFill("solid", fgColor="EFF6FF")
    fill_input = PatternFill("solid", fgColor="FEF3C7")
    fill_win = styles["fill_win"]

    font_banner = styles["font_banner"]
    font_sub = styles["font_sub"]
    font_hdr = styles["font_hdr"]
    font_body = styles["font_body"]
    font_bold = styles["font_bold"]
    border = styles["border"]

    ws.merge_cells("A1:R1")
    ws["A1"] = f"CHECKLIST DE POTENCIAL EN 3 NIVELES • UMBRAL REBOTE {CHECKLIST_MIN_PROB_REBOTE:.2f} ({ts_txt})"
    ws["A1"].fill, ws["A1"].font = fill_banner, font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:R2")
    ws["A2"] = (
        "4/4 = 🥇 PRIORIDAD ALTA | 3/4 = 👀 RADAR / VIGILAR | <=2/4 = ⛔ DESCARTAR / ESPERA. "
        "Editá C4, E4, G4, I4 para recalcular."
    )
    ws["A2"].fill, ws["A2"].font = fill_sub, font_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    for col_i, txt in [
        (1, "UMBRALES:"),
        (2, "Mín. Apariciones:"),
        (4, "Mín. Prob. Rebote:"),
        (6, "Exigir Escaló SÍ:"),
        (8, "Exigir No Agotada:"),
    ]:
        c = ws.cell(4, col_i, txt)
        c.font, c.fill, c.border = font_bold, fill_card, border
        c.alignment = Alignment(horizontal="right", vertical="center")

    ws["C4"] = CHECKLIST_MIN_APARICIONES
    ws["E4"] = CHECKLIST_MIN_PROB_REBOTE
    ws["G4"] = CHECKLIST_EXIGIR_ESCALO
    ws["I4"] = CHECKLIST_EXIGIR_NO_AGOTADA
    for coord, fmt in [("C4", "0"), ("E4", "0.00"), ("G4", "@"), ("I4", "@")]:
        ws[coord].fill = fill_input
        ws[coord].font = font_bold
        ws[coord].border = border
        ws[coord].number_format = fmt
        ws[coord].alignment = Alignment(horizontal="center", vertical="center")

    base_excel = ctx.get("base_excel", {})
    df_traz = base_excel.get("trazabilidad", pd.DataFrame())
    reg = ctx.get("data_ganadoras", {}).get("registro_verdes", {})

    filas = []
    vistos = set()

    col_mon_traz = _buscar_columna(df_traz, ("Moneda", "Ticker", "Symbol"))
    if not df_traz.empty and col_mon_traz:
        for _, row in df_traz.iterrows():
            _, tk = _normalizar_sym_base(row.get(col_mon_traz))
            if not tk or tk in vistos:
                continue
            vistos.add(tk)
            sym = f"{tk}USDT"
            reg_it = reg.get(sym, {}) if isinstance(reg.get(sym), dict) else {}
            ap_v = max(_a_int_seguro(row.get("Apariciones"), 0), _a_int_seguro(reg_it.get("apariciones_total"), 0))
            gan_h = max(_a_int_seguro(row.get("Ganadoras"), 0), _a_int_seguro(reg_it.get("ganadoras_hist"), 0))
            esc_v = str(reg_it.get("escalo_color") or row.get("Escaló Color") or "")
            if esc_v.upper() == "NAN" or "(AUTO)" in esc_v.upper():
                esc_v = ""
            est_v = str(reg_it.get("estructura_actual") or row.get("Estructura Actual") or "LATERALIZANDO EN PISO")
            if est_v.upper() == "NAN":
                est_v = "LATERALIZANDO EN PISO"
            col_v = str(reg_it.get("color_actual") or row.get("Color Actual") or "VERDE")
            if col_v.upper() == "NAN":
                col_v = "VERDE"

            reb_raw = pd.to_numeric(row.get("Prob. Rebote %"), errors="coerce") if "Prob. Rebote %" in df_traz.columns else np.nan
            if reg_it.get("prob_rebote_pct") is not None:
                reb_v = _normalizar_ratio_0_1(reg_it.get("prob_rebote_pct"), 0.5)
            elif pd.notna(reb_raw) and float(reb_raw) != 0.5:
                reb_v = _normalizar_ratio_0_1(float(reb_raw), 0.5)
            else:
                reb_v = _estimar_prob_rebote_real(ap_v, gan_h, 0.30, est_v, esc_v, _normalizar_pct_100(reg_it.get("prob_ia_e1"), 75.0))

            est_vivo = str(reg_it.get("estado") or "HISTORICO")
            ret_v = reg_it.get("retorno_actual_pct")
            v24_v = reg_it.get("subida_24h_dia_pct")
            chk = _evaluar_checklist_3_niveles({
                "apariciones_total": ap_v,
                "prob_rebote_pct": reb_v,
                "escalo_color": esc_v,
                "estructura_actual": est_v,
            })
            filas.append({
                "moneda": tk,
                "ap": ap_v,
                "reb": reb_v,
                "esc": esc_v if esc_v else "PENDIENTE ESCALAR",
                "est": est_v,
                "col": col_v,
                "gan_h": gan_h,
                "pts": chk["pts"],
                "nivel": chk["nivel"],
                "ref": chk["ref"],
                "est_vivo": est_vivo,
                "ret_v": (_a_float_seguro(ret_v) / 100.0) if ret_v is not None else None,
                "v24_v": (_a_float_seguro(v24_v) / 100.0) if v24_v is not None else None,
            })

    for sym, reg_it in reg.items():
        if not isinstance(reg_it, dict):
            continue
        tk = str(reg_it.get("ticker") or sym.replace("USDT", "")).strip().upper()
        if not tk or tk in vistos:
            continue
        vistos.add(tk)
        ap_v = _a_int_seguro(reg_it.get("apariciones_total"), 1)
        gan_h = _a_int_seguro(reg_it.get("ganadoras_hist"), 0)
        reb_v = _normalizar_ratio_0_1(
            reg_it.get("prob_rebote_pct"),
            _estimar_prob_rebote_real(ap_v, gan_h, 0.30, "Suelo / Base 1d", "", _normalizar_pct_100(reg_it.get("prob_ia_e1"), 75.0)),
        )
        esc_v = str(reg_it.get("escalo_color") or "")
        est_v = str(reg_it.get("estructura_actual") or "Suelo / Base 1d")
        col_v = str(reg_it.get("color_actual") or "VERDE")
        est_vivo = str(reg_it.get("estado") or "PENDIENTE")
        ret_v = reg_it.get("retorno_actual_pct")
        v24_v = reg_it.get("subida_24h_dia_pct")
        chk = _evaluar_checklist_3_niveles({
            "apariciones_total": ap_v,
            "prob_rebote_pct": reb_v,
            "escalo_color": esc_v,
            "estructura_actual": est_v,
        })
        filas.append({
            "moneda": tk,
            "ap": ap_v,
            "reb": reb_v,
            "esc": esc_v if esc_v else "PENDIENTE ESCALAR",
            "est": est_v,
            "col": col_v,
            "gan_h": gan_h,
            "pts": chk["pts"],
            "nivel": chk["nivel"],
            "ref": chk["ref"],
            "est_vivo": est_vivo,
            "ret_v": (_a_float_seguro(ret_v) / 100.0) if ret_v is not None else None,
            "v24_v": (_a_float_seguro(v24_v) / 100.0) if v24_v is not None else None,
        })

    filas.sort(key=lambda x: (-x["pts"], -x["gan_h"], -x["ap"], x["moneda"]))
    start_r = 8
    end_r = max(start_r, start_r + len(filas) - 1)

    ws["K4"] = "PRIORIDAD ALTA:"
    ws["L4"] = f'=COUNTIF(J{start_r}:J{end_r},"🥇 PRIORIDAD ALTA (4/4)")'
    ws["M4"] = "RADAR (3/4):"
    ws["N4"] = f'=COUNTIF(J{start_r}:J{end_r},"👀 RADAR / VIGILAR (3/4)")'
    ws["P4"] = "DESCARTADAS:"
    ws["Q4"] = f'=COUNTIF(J{start_r}:J{end_r},"⛔ DESCARTAR / ESPERA")'
    for coord, fl in [("K4", fill_card), ("L4", fill_alta), ("M4", fill_card), ("N4", fill_radar), ("P4", fill_card), ("Q4", fill_no)]:
        ws[coord].fill = fl
        ws[coord].font = font_bold
        ws[coord].border = border
        ws[coord].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 22

    headers = [
        "Rank", "Moneda", "Apariciones", "Prob. Rebote %", "Escaló Color",
        "Estructura Actual", "Color Actual", "Ganadoras Hist.", "Filtros OK (0-4)",
        "Nivel / Catalogación", "Ref. Subida y Ventana", "F1: Aparic.",
        "F2: Rebote", "F3: Escaló", "F4: No Agot.", "Estado Registro",
        "Retorno Desde Verde", "Var 24h"
    ]
    ws.row_dimensions[7].height = 24
    for ci, h in enumerate(headers, 1):
        c = ws.cell(7, ci, h)
        c.fill, c.font, c.border = fill_hdr, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, f_row in enumerate(filas):
        r = start_r + idx
        ws.row_dimensions[r].height = 19
        pts_v = f_row["pts"]
        row_fl = fill_alta if pts_v == 4 else (fill_radar if pts_v == 3 else fill_no)
        est_vivo = f_row["est_vivo"]

        ws.cell(r, 1, idx + 1)
        ws.cell(r, 2, f_row["moneda"])
        ws.cell(r, 3, f_row["ap"])
        c_rb = ws.cell(r, 4, f_row["reb"])
        ws.cell(r, 5, f_row["esc"])
        ws.cell(r, 6, f_row["est"])
        ws.cell(r, 7, f_row["col"])
        ws.cell(r, 8, f_row["gan_h"])

        f_ap = f"=IF(C{r}>=$C$4,1,0)"
        f_rb = f"=IF(D{r}>=$E$4,1,0)"
        f_es = f'=IF($G$4="SÍ",IF(OR(ISNUMBER(SEARCH("SÍ",E{r})),ISNUMBER(SEARCH("SI",E{r})),ISNUMBER(SEARCH("🚀",E{r}))),1,0),1)'
        f_st = f'=IF($I$4="SÍ",IF(OR(ISNUMBER(SEARCH("AGOTADA",F{r})),ISNUMBER(SEARCH("CAÍDA LIBRE",F{r}))),0,1),1)'

        ws.cell(r, 9, f"=L{r}+M{r}+N{r}+O{r}")
        ws.cell(r, 10, f'=IF(I{r}=4,"🥇 PRIORIDAD ALTA (4/4)",IF(I{r}=3,"👀 RADAR / VIGILAR (3/4)","⛔ DESCARTAR / ESPERA"))')
        ws.cell(r, 11, f_row["ref"])
        ws.cell(r, 12, f_ap)
        ws.cell(r, 13, f_rb)
        ws.cell(r, 14, f_es)
        ws.cell(r, 15, f_st)
        ws.cell(r, 16, est_vivo)
        c_sv = ws.cell(r, 17, f_row["ret_v"])
        c_24 = ws.cell(r, 18, f_row["v24_v"])

        c_rb.number_format = "0.00"
        if c_sv.value is not None:
            c_sv.number_format = "+0.00%;-0.00%;0.00%"
        if c_24.value is not None:
            c_24.number_format = "+0.00%;-0.00%;0.00%"

        for ci in range(1, 19):
            cell = ws.cell(r, ci)
            cell.border = border
            cell.font = font_bold if ci in (2, 8, 9, 10, 16) else font_body
            if ci in (1, 3, 4, 8, 9, 12, 13, 14, 15, 16, 17, 18):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            if ci == 10:
                cell.fill = row_fl
            if ci == 16 and est_vivo == "GANADORA":
                cell.fill = fill_win

    ws.freeze_panes = "C8"
    if filas:
        ws.auto_filter.ref = f"A7:R{end_r}"

    for ci in range(1, 19):
        col_ltr = get_column_letter(ci)
        ws.column_dimensions[col_ltr].width = 28 if ci in (6, 10, 11) else (16 if ci in (2, 5, 7, 8, 16) else 12)

def _poblar_hoja_11_cazador_unificado(wb: openpyxl.Workbook, nombre_hoja: str, ctx: dict, ts_txt: str, styles: dict) -> None:
    if nombre_hoja in wb.sheetnames:
        del wb[nombre_hoja]

    ws = wb.create_sheet(nombre_hoja)
    ws.views.sheetView[0].showGridLines = True
    ws.sheet_properties.tabColor = "7C3AED"

    fill_banner = styles["fill_banner"]
    fill_sub = styles["fill_sub"]
    fill_hdr = styles["fill_hdr"]
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    font_banner = styles["font_banner"]
    font_sub = styles["font_sub"]
    font_hdr = styles["font_hdr"]
    font_body = styles["font_body"]
    font_bold = styles["font_bold"]
    border = styles["border"]

    headers = [
        "Fecha", "Moneda", "Catalogación", "Prob. IA (%)", "Precio Inicial ($)",
        "Estructura 1D", "Entrega Pre-Explosión", "Resultado Auditado", "Diagnóstico 6 Leyes"
    ]
    rows = ctx.get("cazador_unificado_rows", [])

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = f"PUENTE CAZADOR TÁCTICO (ETAPA 1) -> PRE-EXPLOSIÓN (ETAPA 2) ({ts_txt})"
    ws["A1"].fill, ws["A1"].font = fill_banner, font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    ws["A2"] = f"Trazabilidad sincronizada desde Cazador Táctico ({len(rows)} registros auditados)."
    ws["A2"].fill, ws["A2"].font = fill_sub, font_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[4].height = 24
    for ci, h in enumerate(headers, 1):
        c = ws.cell(4, ci, h)
        c.fill, c.font, c.border = fill_hdr, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, r_it in enumerate(rows, 5):
        ws.row_dimensions[idx].height = 19
        fl = fill_zebra if idx % 2 == 0 else PatternFill(fill_type=None)
        ws.cell(idx, 1, r_it.get("Fecha", ""))
        ws.cell(idx, 2, r_it.get("Moneda", ""))
        ws.cell(idx, 3, r_it.get("Catalogación", ""))
        ws.cell(idx, 4, _a_float_seguro(r_it.get("Prob. IA (%)"), 75.0))
        c_pi = ws.cell(idx, 5, _a_float_seguro(r_it.get("Precio Inicial ($)"), 0.0))
        ws.cell(idx, 6, r_it.get("Estructura 1D", ""))
        ws.cell(idx, 7, r_it.get("Entrega Pre-Explosión", ""))
        ws.cell(idx, 8, r_it.get("Resultado Auditado", ""))
        ws.cell(idx, 9, r_it.get("Diagnóstico 6 Leyes", ""))
        c_pi.number_format = "$#,##0.00000"
        for ci in range(1, len(headers) + 1):
            cell = ws.cell(idx, ci)
            if fl.fill_type:
                cell.fill = fl
            cell.font = font_bold if ci in (2, 7) else font_body
            cell.border = border
            if ci in (1, 2, 3, 4, 8):
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "C5"
    if rows:
        ws.auto_filter.ref = f"A4:I{4 + len(rows)}"
    for ci in range(1, len(headers) + 1):
        ltr = get_column_letter(ci)
        ws.column_dimensions[ltr].width = 44 if ci == 9 else (24 if ci in (6, 7) else 15)

def _poblar_hoja_precision_trader_rojas(wb: openpyxl.Workbook, nombre_hoja: str, ctx: dict, ts_txt: str, styles: dict) -> None:
    if nombre_hoja in wb.sheetnames:
        del wb[nombre_hoja]

    ws = wb.create_sheet(nombre_hoja)
    ws.views.sheetView[0].showGridLines = True
    ws.sheet_properties.tabColor = "2563EB"

    fill_banner = styles["fill_banner"]
    fill_sub = styles["fill_sub"]
    fill_hdr = styles["fill_hdr"]
    fill_bench = PatternFill("solid", fgColor="E2E8F0")
    fill_ok = PatternFill("solid", fgColor="DCFCE7")
    fill_mid = PatternFill("solid", fgColor="FEF3C7")
    fill_wait = PatternFill("solid", fgColor="FEE2E2")

    font_banner = styles["font_banner"]
    font_sub = styles["font_sub"]
    font_hdr = styles["font_hdr"]
    font_body = styles["font_body"]
    font_bold = styles["font_bold"]
    border = styles["border"]

    df_reg = ctx.get("base_excel", {}).get("registro_maestro", pd.DataFrame())
    bench_ob = ctx.get("bench_ob", 1.45)
    bench_app = ctx.get("bench_app", CHECKLIST_MIN_APARICIONES)
    bench_subida = TP1_MEDIANA_ROJAS_PCT
    bench_tp2 = TP2_MEDIA_ROJAS_PCT
    total_gan_hist = 725
    pct_gan_rojo = 0.731

    if not df_reg.empty and "Estado" in df_reg.columns:
        gan_df = df_reg[df_reg["Estado"].astype(str).str.contains("GANADORA", na=False)].copy()
        if len(gan_df) > 0:
            total_gan_hist = int(len(gan_df))
            if "Semáforo Máx" in gan_df.columns:
                rojas_g = int(gan_df["Semáforo Máx"].astype(str).str.contains("ROJO", na=False).sum())
                pct_gan_rojo = round(rojas_g / total_gan_hist, 4)

    headers = [
        "Rank", "Moneda", "Ruta Colores", "Procesos Previos / Ola",
        "OB Ratio Vivo", "Vol Surge 1h", "RSI 1h", "Spread MA 15m (%)",
        "Apariciones", "Vol Vela 15m (x)", "Precisión Entrada (%)",
        "Decisión de Precisión Trader", "Qué Falta Exactamente Antes de la Explosión",
        "Precio Entrada ($)", "Stop Loss (-3.5%)", "TP1 Mediana (+15.5%)",
        "TP2 Media (+23.5%)", "Diagnóstico Técnico 15m"
    ]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = f"PRECISIÓN TRADER • MONEDAS EN 🔴 ROJO ANTES DE EXPLOSIÓN ({ts_txt})"
    ws["A1"].fill, ws["A1"].font = fill_banner, font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    ws["A2"] = (
        f"ADN real auditoría ({total_gan_hist} ganadoras): {pct_gan_rojo*100:.1f}% detonaron en ROJO | "
        f"OB Mediano: {bench_ob:.2f}x | TP1 Mediana: +{bench_subida*100:.1f}% | TP2 Media: +{bench_tp2*100:.1f}% (excluye monedas ya explotadas >=+12%)."
    )
    ws["A2"].fill, ws["A2"].font = fill_sub, font_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[4].height = 22
    ws.cell(4, 1, "PATRÓN")
    ws.cell(4, 2, "GANADORAS")
    ws.cell(4, 3, "🟢->🟡->🔴")
    ws.cell(4, 4, "PROCESOS OK")
    ws.cell(4, 5, bench_ob)
    ws.cell(4, 6, 1.25)
    ws.cell(4, 7, 33.0)
    ws.cell(4, 8, 2.20)
    ws.cell(4, 9, bench_app)
    ws.cell(4, 10, 1.35)
    ws.cell(4, 11, 1.0)
    ws.cell(4, 12, "UMBRAL DISPARO")
    ws.cell(4, 13, "6/6: OB>=1.45x + Vol1h>=1.25x + RSI 33-68 + Spread<=2.20% + Ap>=4 + Vol15m>=1.35x")
    ws.cell(4, 14, "-")
    ws.cell(4, 15, STOP_LOSS_PRECISION_PCT)
    ws.cell(4, 16, bench_subida)
    ws.cell(4, 17, bench_tp2)
    ws.cell(4, 18, "Gatillo antes de vela explosiva")

    ws.cell(4, 5).number_format = "0.00\"x\""
    ws.cell(4, 6).number_format = "0.00\"x\""
    ws.cell(4, 7).number_format = "0.0"
    ws.cell(4, 8).number_format = "0.00\"%\""
    ws.cell(4, 10).number_format = "0.00\"x\""
    ws.cell(4, 11).number_format = "0%"
    ws.cell(4, 15).number_format = "+0.0%;-0.0%;0.0%"
    ws.cell(4, 16).number_format = "+0.0%;-0.0%;0.0%"
    ws.cell(4, 17).number_format = "+0.0%;-0.0%;0.0%"

    for ci in range(1, len(headers) + 1):
        c = ws.cell(4, ci)
        c.fill = fill_bench
        c.font = font_bold
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[6].height = 24
    for ci, h in enumerate(headers, 1):
        c = ws.cell(6, ci, h)
        c.fill, c.font, c.border = fill_hdr, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    rojas_vivas = ctx.get("rojas_precision", [])
    start_r = 7
    for idx, it in enumerate(rojas_vivas, start_r):
        ws.row_dimensions[idx].height = 21
        p_act = _a_float_seguro(it.get("precio_actual"), 0.0)
        ob_v = _a_float_seguro(it.get("ob_ratio_real"), 1.0)
        vs_v = _a_float_seguro(it.get("vol_surge"), 1.0)
        rsi_v = _a_float_seguro(it.get("rsi_1h"), 50.0)
        sp_v = _a_float_seguro(it.get("spread_ma_pct"), 9.99)
        ap_v = _a_int_seguro(it.get("apariciones_total"), 1)
        v15_v = _a_float_seguro(it.get("vol_ratio_15m"), 1.0)
        pts_p = _a_int_seguro(it.get("pts_precision"), 0)
        pre_lim = bool(it.get("pre_limit_ok", False))

        row_fl = fill_ok if pts_p == 6 else (fill_mid if (pts_p >= 4 or pre_lim) else fill_wait)

        ws.cell(idx, 1, idx - start_r + 1)
        ws.cell(idx, 2, it.get("ticker"))
        ws.cell(idx, 3, it.get("ruta_colores_txt", "🔴"))
        ws.cell(idx, 4, it.get("procesos_previos_txt", "✅ Radar Pre-Exp"))
        c_ob = ws.cell(idx, 5, ob_v)
        c_vs = ws.cell(idx, 6, vs_v)
        c_rs = ws.cell(idx, 7, rsi_v)
        c_sp = ws.cell(idx, 8, sp_v)
        ws.cell(idx, 9, ap_v)
        c_v15 = ws.cell(idx, 10, v15_v)

        f_prec = (
            f"=ROUND(((IF(E{idx}>=$E$4,1,0)+IF(F{idx}>=$F$4,1,0)"
            f"+IF(AND(G{idx}>=$G$4,G{idx}<=68),1,0)+IF(H{idx}<=$H$4,1,0)"
            f"+IF(I{idx}>=$I$4,1,0)+IF(J{idx}>=$J$4,1,0))/6),2)"
        )
        c_pr = ws.cell(idx, 11, f_prec)

        f_dec = (
            f'=IF(K{idx}>=1,"🟢 DISPARO DE PRECISIÓN (COMPRAR MERCADO AHORA)",'
            f'IF(K{idx}>=0.66,"🟡 PRE-GATILLO LIMIT (50% SPOT + 50% -1.8%)","🔴 EN COMPRESIÓN (ESPERAR CIERRE 15M)"))'
        )
        ws.cell(idx, 12, f_dec)
        ws.cell(idx, 13, it.get("que_falta_txt", ""))

        c_en = ws.cell(idx, 14, p_act)
        c_st = ws.cell(idx, 15, f"=N{idx}*(1+$O$4)")
        c_tp1 = ws.cell(idx, 16, f"=N{idx}*(1+$P$4)")
        c_tp2 = ws.cell(idx, 17, f"=N{idx}*(1+$Q$4)")
        ws.cell(idx, 18, it.get("motivo_15m", ""))

        c_ob.number_format = "0.00\"x\""
        c_vs.number_format = "0.00\"x\""
        c_rs.number_format = "0.0"
        c_sp.number_format = "0.00\"%\""
        c_v15.number_format = "0.00\"x\""
        c_pr.number_format = "0%"
        c_en.number_format = "$#,##0.00000"
        c_st.number_format = "$#,##0.00000"
        c_tp1.number_format = "$#,##0.00000"
        c_tp2.number_format = "$#,##0.00000"

        for ci in range(1, len(headers) + 1):
            cell = ws.cell(idx, ci)
            cell.fill = row_fl
            cell.font = font_bold if ci in (1, 2, 11, 12, 13) else font_body
            cell.border = border
            if ci in (1, 3, 5, 6, 7, 8, 9, 10, 11):
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "C7"
    if rojas_vivas:
        ws.auto_filter.ref = f"A6:R{start_r + len(rojas_vivas) - 1}"

    for ci in range(1, len(headers) + 1):
        ltr = get_column_letter(ci)
        ws.column_dimensions[ltr].width = 44 if ci == 13 else (36 if ci in (12, 18) else (28 if ci == 4 else (16 if ci in (2, 11, 14, 15, 16, 17) else 13)))

def paso_5_actualizar_excel(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info(f"[PASO 5/6] Actualizando {EXCEL_PRE_FILE} sincronizado 100%...")
    base_excel = ctx.get("base_excel", {})
    ruta_base = base_excel.get("ruta_base", "")
    ts_txt = _extraer_dt_art(ctx).strftime("%Y-%m-%d %H:%M ART")

    if os.path.exists(EXCEL_PRE_FILE):
        wb = openpyxl.load_workbook(EXCEL_PRE_FILE)
    elif ruta_base and os.path.exists(ruta_base):
        wb = openpyxl.load_workbook(ruta_base)
    else:
        wb = openpyxl.Workbook()
        if wb.active and wb.active.title == "Sheet":
            del wb["Sheet"]

    hojas_a_limpiar = [
        "0_TOP_OPERATIVO_MATRIZ",
        "0_RESUMEN_VER_AMA_ROJ",
        "1_PRE_EXPLOSION_ACTIVO",
        "2_PERDEDORAS_CRUCE",
        "3_CATALOGO_339_MONEDAS",
        "7_TOP_OPERATIVO_MATRIZ",
        "7_RESUMEN_VER_AMA_ROJ",
        "7_CHECKLIST_POTENCIAL",
        "7_AUDITORIA_ESTADOS_Y_ROTACION",
        "8_RESUMEN_VER_AMA_ROJ",
        "8_CORTE_NUEVO_CRUZADO",
        "9_CHECKLIST_POTENCIAL",
        "9_PERDEDORAS_NUEVO",
        "10_CORTE_Y_AUTOPSIA",
        "10_AUTOPSIA_GANADORAS",
        "11_CAZADOR_TACTICO_UNIFICADO",
        "12_AUTOPSIA_GANADORAS",
        "13_PRECISION_TRADER_ROJAS",
    ]
    for hn in hojas_a_limpiar:
        if hn in wb.sheetnames:
            del wb[hn]

    fill_banner = PatternFill("solid", fgColor="0F172A")
    fill_sub = PatternFill("solid", fgColor="F1F5F9")
    fill_hdr = PatternFill("solid", fgColor="1E293B")
    fill_verde = PatternFill("solid", fgColor="DCFCE7")
    fill_amarillo = PatternFill("solid", fgColor="FEF3C7")
    fill_rojo = PatternFill("solid", fgColor="FEE2E2")
    fill_win = PatternFill("solid", fgColor="DBEAFE")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_tot = PatternFill("solid", fgColor="E2E8F0")

    font_banner = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, italic=True, color="334155")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=10, color="0F172A")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    styles = {
        "fill_banner": fill_banner,
        "fill_sub": fill_sub,
        "fill_hdr": fill_hdr,
        "fill_win": fill_win,
        "font_banner": font_banner,
        "font_sub": font_sub,
        "font_hdr": font_hdr,
        "font_body": font_body,
        "font_bold": font_bold,
        "border": border,
    }

    def _preparar_banner(ws, titulo: str, subtitulo: str, n_cols: int):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        c1 = ws.cell(1, 1, titulo)
        c1.fill = fill_banner
        c1.font = font_banner
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
        c2 = ws.cell(2, 1, subtitulo)
        c2.fill = fill_sub
        c2.font = font_sub
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 20

    def _estilo_encabezado(ws, row_num: int, headers: list):
        ws.row_dimensions[row_num].height = 24
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row_num, ci, h)
            c.fill, c.font, c.border = fill_hdr, font_hdr, border
            c.alignment = Alignment(horizontal="center", vertical="center")

    _poblar_hoja_top_operativo(wb, "0_TOP_OPERATIVO_MATRIZ", 0, ctx, ts_txt, styles)
    stats_universo = _poblar_hoja_7_auditoria_estados(wb, "7_AUDITORIA_ESTADOS_Y_ROTACION", ctx, ts_txt, styles)

    ws8 = wb.create_sheet("8_RESUMEN_VER_AMA_ROJ")
    ws8.views.sheetView[0].showGridLines = True
    headers_8 = [
        "Bloque", "Rank", "Moneda", "Ruta Colores", "Precio Actual ($)",
        "Retorno Desde Verde (%)", "Var 24h (%)", "Score / Precisión (%)", "Señal 15m / Catálogo"
    ]
    _preparar_banner(
        ws8,
        f"PRE-EXPLOSIÓN • PANEL VISUAL VERDE / AMARILLO / ROJO ({ts_txt})",
        f"Universo completo de {len(ctx.get('activas_ranking', []))} monedas auditadas sin duplicados ni invalidadas.",
        len(headers_8),
    )
    _estilo_encabezado(ws8, 4, headers_8)

    r_idx = 5
    for bloque_nom, lista_b, campo_pct, fila_fill in [
        ("🟢 VERDE (Recién Graduada)", ctx.get("top_verde", []), "prioridad_verde_pct", fill_verde),
        ("🟡 AMARILLO (Resorte Piso)", ctx.get("top_amarillo", []), "evolucion_resorte_pct", fill_amarillo),
        ("🔴 ROJO (Top 5 Operar)", ctx.get("top_rojo", []), "precision_pct", fill_rojo),
    ]:
        for rk, it in enumerate(lista_b[:5], 1):
            ws8.row_dimensions[r_idx].height = 20
            ws8.cell(r_idx, 1, bloque_nom)
            ws8.cell(r_idx, 2, rk)
            ws8.cell(r_idx, 3, it.get("ticker"))
            ws8.cell(r_idx, 4, it.get("ruta_colores_txt", "🟢"))
            c_p = ws8.cell(r_idx, 5, _a_float_seguro(it.get("precio_actual"), 0.0))
            c_sv = ws8.cell(r_idx, 6, round(_a_float_seguro(it.get("retorno_actual_pct"), 0.0) / 100.0, 4))
            c_v24 = ws8.cell(r_idx, 7, round(_a_float_seguro(it.get("subida_24h_dia_pct"), 0.0) / 100.0, 4))
            ws8.cell(r_idx, 8, _a_int_seguro(it.get(campo_pct), 0))
            detalle_txt = (it.get("que_falta_txt") or it.get("motivo_15m")) if bloque_nom.startswith("🔴") else it.get("catalogo_historico", "")
            ws8.cell(r_idx, 9, detalle_txt)
            c_p.number_format = "$#,##0.00000"
            c_sv.number_format = "+0.00%;-0.00%;0.00%"
            c_v24.number_format = "+0.00%;-0.00%;0.00%"
            for ci in range(1, 10):
                cell = ws8.cell(r_idx, ci)
                cell.fill = fila_fill
                cell.font = font_bold if ci in (1, 3, 8) else font_body
                cell.border = border
                if ci in (2, 4, 8):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            r_idx += 1

    r_tab = max(17, r_idx + 2)
    _estilo_encabezado(ws8, r_tab, ["Color Semáforo", "Monedas Auditadas", "Con Cierre Ganador (+8%)", "Efectividad Real %"])
    for offset, (lbl_c, key_c) in enumerate([
        ("🟢 VERDE (Entrada)", "VERDE"),
        ("🟡 AMARILLO (Resorte)", "AMARILLO"),
        ("🔴 ROJO (Disparo)", "ROJO"),
    ], 1):
        rr = r_tab + offset
        st_c = stats_universo[key_c]
        ws8.row_dimensions[rr].height = 20
        ws8.cell(rr, 1, lbl_c)
        ws8.cell(rr, 2, st_c["total"])
        ws8.cell(rr, 3, st_c["ganadoras"])
        c_ef = ws8.cell(rr, 4, f"=IF(B{rr}>0,C{rr}/B{rr},0)")
        c_ef.number_format = "0.0%"
        for ci in range(1, 5):
            cell = ws8.cell(rr, ci)
            cell.font = font_bold if ci in (1, 4) else font_body
            cell.border = border
            if ci >= 2:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    r_tot = r_tab + 4
    ws8.row_dimensions[r_tot].height = 21
    ws8.cell(r_tot, 1, "TOTAL UNIVERSO AUDITADO")
    ws8.cell(r_tot, 2, f"=SUM(B{r_tab+1}:B{r_tab+3})")
    ws8.cell(r_tot, 3, f"=SUM(C{r_tab+1}:C{r_tab+3})")
    c_eft8 = ws8.cell(r_tot, 4, f"=IF(B{r_tot}>0,C{r_tot}/B{r_tot},0)")
    c_eft8.number_format = "0.0%"
    for ci in range(1, 5):
        cell = ws8.cell(r_tot, ci)
        cell.fill = fill_tot
        cell.font = font_bold
        cell.border = border
        if ci >= 2:
            cell.alignment = Alignment(horizontal="center", vertical="center")

    if r_idx > 5:
        ch1 = BarChart()
        ch1.type = "col"
        ch1.style = 10
        ch1.title = "Score / Precisión (%) por Moneda (Verde / Amarillo / Rojo)"
        ch1.y_axis.title = "Score / Precisión (%)"
        ch1.x_axis.title = "Moneda"
        data_ref1 = Reference(ws8, min_col=8, min_row=4, max_row=r_idx - 1)
        cats_ref1 = Reference(ws8, min_col=3, min_row=5, max_row=r_idx - 1)
        ch1.add_data(data_ref1, titles_from_data=True)
        ch1.set_categories(cats_ref1)
        ch1.legend = None
        ch1.width = 18
        ch1.height = 9
        ws8.add_chart(ch1, "K4")
    ws8.freeze_panes = "A5"

    _poblar_hoja_checklist_3_niveles(wb, "9_CHECKLIST_POTENCIAL", ctx, ts_txt, styles)

    ws10 = wb.create_sheet("10_CORTE_Y_AUTOPSIA")
    headers_10 = [
        "Ticker", "Ruta Colores", "Fecha Verde", "Estado", "Precio Verde ($)", "Precio Actual ($)",
        "Retorno Desde Verde (%)", "Var 24h (%)", "RSI 1h", "Vol Surge", "OB Ratio Vivo",
        "Apariciones", "Ganadoras Hist.", "Señal Gatillo 15m", "Prioridad Verde (%)",
        "Evolución Resorte (%)", "Prob. Rojo (%)", "Catálogo Histórico"
    ]
    _preparar_banner(
        ws10,
        f"UNIVERSO COMPLETO PRE-EXPLOSIÓN EN VIVO ({len(ctx.get('activas_ranking', []))} MONEDAS • {ts_txt})",
        "Todas las monedas del historial (Oct-Dic 2026) evaluadas en tiempo real contra Binance Spot.",
        len(headers_10),
    )
    _estilo_encabezado(ws10, 4, headers_10)

    activas_list = ctx.get("activas_ranking", [])
    for idx, it in enumerate(activas_list, 5):
        ws10.row_dimensions[idx].height = 19
        est_str = str(it.get("estado") or "")
        row_fill = fill_win if est_str == "GANADORA" else (fill_zebra if idx % 2 == 0 else PatternFill(fill_type=None))

        ws10.cell(idx, 1, it.get("ticker"))
        ws10.cell(idx, 2, it.get("ruta_colores_txt", "🟢"))
        ws10.cell(idx, 3, it.get("fecha_verde"))
        ws10.cell(idx, 4, est_str)
        c_pi = ws10.cell(idx, 5, _a_float_seguro(it.get("precio_verde"), 0.0))
        c_pa = ws10.cell(idx, 6, _a_float_seguro(it.get("precio_actual"), 0.0))
        c_sub = ws10.cell(idx, 7, round(_a_float_seguro(it.get("retorno_actual_pct"), 0.0) / 100.0, 4))
        c_24 = ws10.cell(idx, 8, round(_a_float_seguro(it.get("subida_24h_dia_pct"), 0.0) / 100.0, 4))
        ws10.cell(idx, 9, _a_float_seguro(it.get("rsi_1h"), 50.0))
        ws10.cell(idx, 10, _a_float_seguro(it.get("vol_surge"), 1.0))
        ws10.cell(idx, 11, _a_float_seguro(it.get("ob_ratio_real"), 1.0))
        ws10.cell(idx, 12, _a_int_seguro(it.get("apariciones_total"), 1))
        ws10.cell(idx, 13, _a_int_seguro(it.get("ganadoras_hist"), 0))
        ws10.cell(idx, 14, it.get("motivo_15m", ""))
        ws10.cell(idx, 15, _a_int_seguro(it.get("prioridad_verde_pct"), 50))
        ws10.cell(idx, 16, _a_int_seguro(it.get("evolucion_resorte_pct"), 50))
        ws10.cell(idx, 17, _a_int_seguro(it.get("prob_rojo_pct"), 50))
        ws10.cell(idx, 18, it.get("catalogo_historico", ""))

        c_pi.number_format = "$#,##0.00000"
        c_pa.number_format = "$#,##0.00000"
        c_sub.number_format = "+0.00%;-0.00%;0.00%"
        c_24.number_format = "+0.00%;-0.00%;0.00%"
        for ci in range(1, 19):
            cell = ws10.cell(idx, ci)
            if row_fill.fill_type:
                cell.fill = row_fill
            cell.font = font_bold if ci == 1 else font_body
            cell.border = border

    ws10.freeze_panes = "B5"
    if activas_list:
        ws10.auto_filter.ref = f"A4:R{4 + len(activas_list)}"

    _poblar_hoja_11_cazador_unificado(wb, "11_CAZADOR_TACTICO_UNIFICADO", ctx, ts_txt, styles)

    ws12 = wb.create_sheet("12_AUTOPSIA_GANADORAS")
    ws12.sheet_properties.tabColor = "16A34A"
    headers_12 = [
        "Rank Binance", "Moneda Spot", "Precio Actual ($)", "Subida 24h (%)", "Volumen 24h (M$)",
        "Diagnóstico de Cobertura", "1ª Detección Cazador", "Precio 1ª Detección ($)",
        "Apariciones Previas", "Ruta Colores Recorrida", "Entrada a Rojo (TS)", "Retorno Desde Detección (%)"
    ]
    _preparar_banner(
        ws12,
        f"AUTOPSIA HACIA ATRÁS • TOP GANADORAS BINANCE SPOT 24H ({ts_txt})",
        "Verifica cada ganadora real de Binance contra nuestra base y cierra su ciclo como GANADORA en el sistema.",
        len(headers_12),
    )
    _estilo_encabezado(ws12, 4, headers_12)

    for idx, au in enumerate(ctx.get("autopsia_ganadoras", []), 5):
        ws12.row_dimensions[idx].height = 20
        es_anticipada = "ANTICIPADA" in str(au.get("diagnostico") or "")
        row_fl = fill_verde if es_anticipada else fill_amarillo

        ws12.cell(idx, 1, _a_int_seguro(au.get("rank_binance"), idx - 4))
        ws12.cell(idx, 2, au.get("ticker"))
        c_pa = ws12.cell(idx, 3, _a_float_seguro(au.get("precio_actual"), 0.0))
        c_s24 = ws12.cell(idx, 4, round(_a_float_seguro(au.get("subida_24h_pct"), 0.0) / 100.0, 4))
        c_vm = ws12.cell(idx, 5, _a_float_seguro(au.get("vol_24h_m"), 0.0))
        ws12.cell(idx, 6, au.get("diagnostico"))
        ws12.cell(idx, 7, au.get("fecha_1ra_deteccion"))
        c_pd = ws12.cell(idx, 8, _a_float_seguro(au.get("precio_1ra_deteccion"), 0.0))
        ws12.cell(idx, 9, _a_int_seguro(au.get("apariciones_previas"), 0))
        ws12.cell(idx, 10, au.get("ruta_colores"))
        ws12.cell(idx, 11, au.get("ts_entrada_rojo"))
        c_rd = ws12.cell(idx, 12, round(_a_float_seguro(au.get("retorno_desde_deteccion_pct"), 0.0) / 100.0, 4))

        c_pa.number_format = "$#,##0.00000"
        c_s24.number_format = "+0.00%;-0.00%;0.00%"
        c_vm.number_format = "$#,##0.00"
        c_pd.number_format = "$#,##0.00000"
        c_rd.number_format = "+0.00%;-0.00%;0.00%"

        for ci in range(1, len(headers_12) + 1):
            cell = ws12.cell(idx, ci)
            cell.fill = row_fl
            cell.font = font_bold if ci in (1, 2, 4, 6, 10, 12) else font_body
            cell.border = border
            if ci in (1, 7, 9, 10, 11):
                cell.alignment = Alignment(horizontal="center", vertical="center")

    ws12.freeze_panes = "C5"

    _poblar_hoja_precision_trader_rojas(wb, "13_PRECISION_TRADER_ROJAS", ctx, ts_txt, styles)

    for ws in [ws8, ws10, ws12]:
        for col in ws.columns:
            col_idx = col[0].column
            letter = get_column_letter(col_idx)
            ws.column_dimensions[letter].width = 40 if col_idx in (6, 9, 14, 18) else 17

    def _orden_pestana(titulo: str):
        m = re.match(r"^(\d+)_", titulo)
        return (int(m.group(1)) if m else 999, titulo)

    wb._sheets = sorted(wb._sheets, key=lambda s: _orden_pestana(s.title))

    wb.save(EXCEL_PRE_FILE)

    if os.path.exists(EXCEL_PRE_FILE):
        for dup in base_excel.get("otros_archivos_duplicados", []):
            try:
                if os.path.exists(dup) and os.path.abspath(dup) != os.path.abspath(EXCEL_PRE_FILE):
                    os.remove(dup)
                    log.info(f"Archivo previo limpiado tras migrar a {EXCEL_PRE_FILE}: '{dup}'")
            except Exception:
                pass

    ctx["excel_pre_path"] = EXCEL_PRE_FILE
    return ctx

def _enviar_telegram(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if tid:
        payload["message_thread_id"] = tid
    try:
        r = requests.post(url, json=payload, timeout=15).json()
        if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
            payload.pop("message_thread_id", None)
            requests.post(url, json=payload, timeout=15)
    except Exception as e:
        log.warning(f"Error enviando Telegram: {e}")

def _enviar_documento_telegram(ruta_archivo: str, caption: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(ruta_archivo):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    data = {
        "chat_id": TELEGRAM_CHAT_ID,
        "caption": caption[:1020],
        "parse_mode": "HTML",
    }
    if tid:
        data["message_thread_id"] = tid
    try:
        with open(ruta_archivo, "rb") as f:
            r = requests.post(url, data=data, files={"document": f}, timeout=25).json()
            if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
                data.pop("message_thread_id", None)
                f.seek(0)
                requests.post(url, data=data, files={"document": f}, timeout=25)
    except Exception as e:
        log.warning(f"Error enviando documento Telegram: {e}")

def _formatear_bloque_lista(titulo: str, items: list, campo_pct: str, etiqueta_pct: str, incluir_tec: bool = False) -> str:
    items_limpios = [
        it for it in (items or [])
        if str(it.get("estado") or "PENDIENTE").upper() == "PENDIENTE"
        and _a_float_seguro(it.get("subida_24h_dia_pct"), 0.0) < MAX_VAR_24H_ANTES_EXPLOSION
        and (
            bool(it.get("prioridad_etapa2_hoy"))
            or "DESCARTAR" not in str(it.get("checklist_nivel") or "").upper()
        )
    ]
    n_ok = min(5, len(items_limpios))
    titulo_ajustado = titulo.replace("TOP 5", f"TOP {n_ok}") if n_ok > 0 else titulo
    lineas = [f"{titulo_ajustado}\n"]
    if not items_limpios:
        lineas.append("• <i>Sin monedas válidas en esta etapa en el ciclo actual.</i>\n")
        return "\n".join(lineas)
    for idx, it in enumerate(items_limpios[:5], 1):
        tk = html.escape(str(it.get("ticker", "")))
        p_txt = formatear_precio(it.get("precio_actual"))
        pct_val = _a_int_seguro(it.get(campo_pct), 0)
        ret_v = _a_float_seguro(it.get("retorno_actual_pct"), 0.0)
        v24 = _a_float_seguro(it.get("subida_24h_dia_pct"), 0.0)
        ruta_raw = str(it.get("ruta_colores_txt") or "").strip()
        partes_ruta = [p.strip() for p in ruta_raw.split("->") if p.strip()]
        ruta_c = html.escape("->".join(partes_ruta) if partes_ruta else "🟢")
        u_tr = f"https://www.binance.com/es/trade/{tk}_USDT"
        if incluir_tec:
            rsi_v = _a_float_seguro(it.get("rsi_1h"), 50.0)
            vs_v = _a_float_seguro(it.get("vol_surge"), 1.0)
            ob_v = _a_float_seguro(it.get("ob_ratio_real"), 1.0)
            v15_v = _a_float_seguro(it.get("vol_ratio_15m"), 1.0)
            falta_txt = html.escape(str(it.get("que_falta_txt") or it.get("motivo_15m") or ""))
            extra_tec = (
                f" | RSI1h {rsi_v:.0f} · Vol1h {_formatear_ratio_vol(vs_v)} · "
                f"Vol15m {_formatear_ratio_vol(v15_v)} · OB {ob_v:.2f}x\n   <i>{falta_txt}</i>"
            )
        else:
            ia_e1 = _normalizar_pct_100(it.get("prob_ia_e1"), 0.0)
            cat = html.escape(str(it.get("catalogo_historico", "")))
            pref_ia = f"IA Cazador: {ia_e1:.1f}% | " if ia_e1 > 0 else ""
            extra_tec = f"\n   <i>{pref_ia}{cat}</i>"
        lineas.append(
            f"{idx}. <b>{tk}</b> [{ruta_c}] | {etiqueta_pct}: <b>{pct_val}%</b> | "
            f"<code>{p_txt}</code> (Verde {ret_v:+.1f}% | 24h {v24:+.1f}%) • <a href=\"{u_tr}\">Spot</a>{extra_tec}"
        )
    return "\n".join(lineas) + "\n"

def paso_6_notificar_telegram(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        log.error("Sin datos de mercado de Binance; se omite notificación.")
        return ctx
    log.info("[PASO 6/6] Enviando bloques filtrados, alertas sincronizadas y Excel a Telegram...")
    dt_art = _extraer_dt_art(ctx)
    reporte = ctx.get("reporte_pre", {})
    ts_txt = dt_art.strftime("%Y-%m-%d %H:%M ART")

    gatillos = ctx.get("alertas_gatillo_15m", [])
    if gatillos:
        lineas_g = [f"⚡ <b>ALERTA GATILLO 15M ACTIVADO 6/6 (COMPRAR MERCADO)</b>\n🗓️ <code>{ts_txt}</code>\n"]
        for g in gatillos[:5]:
            tk = html.escape(str(g.get("ticker", "")))
            p_act = _a_float_seguro(g.get("precio_actual"), 0.0)
            p_txt = formatear_precio(p_act)
            tp1_txt = formatear_precio(p_act * (1.0 + TP1_MEDIANA_ROJAS_PCT))
            sl_txt = formatear_precio(p_act * (1.0 + STOP_LOSS_PRECISION_PCT))
            ruta_c = html.escape(str(g.get("ruta_colores_txt", "🟢->🟡->🔴")))
            mot = html.escape(str(g.get("motivo_15m", "")))
            u_tr = f"https://www.binance.com/es/trade/{tk}_USDT"
            lineas_g.append(
                f"🚀 <b>{tk}</b> [{ruta_c}] en <code>{p_txt}</code> (TP1: <code>{tp1_txt}</code> | SL: <code>{sl_txt}</code>) • <a href=\"{u_tr}\">Abrir Spot</a>\n"
                f"   <i>{mot}</i>"
            )
        _enviar_telegram("\n".join(lineas_g))

    pre_lims = ctx.get("alertas_pre_limit", [])
    if pre_lims:
        lineas_l = [f"🎯 <b>ALERTA PRE-GATILLO ROJO (ORDEN LIMIT ESCALONADA)</b>\n🗓️ <code>{ts_txt}</code>\n"]
        for g in pre_lims[:5]:
            tk = html.escape(str(g.get("ticker", "")))
            p_act = _a_float_seguro(g.get("precio_actual"), 0.0)
            p_txt = formatear_precio(p_act)
            p_lim2 = formatear_precio(p_act * 0.982)
            ob_v = _a_float_seguro(g.get("ob_ratio_real"), 1.0)
            sp_v = _a_float_seguro(g.get("spread_ma_pct"), 0.0)
            u_tr = f"https://www.binance.com/es/trade/{tk}_USDT"
            lineas_l.append(
                f"🟡 <b>{tk}</b> | Limit 50% en <code>{p_txt}</code> + 50% en <code>{p_lim2}</code> | "
                f"OB <b>{ob_v:.2f}x</b> · Spread {sp_v:.2f}% • <a href=\"{u_tr}\">Spot</a>"
            )
        _enviar_telegram("\n".join(lineas_l))

    msg_verde = _formatear_bloque_lista(
        f"🟢 <b>PRE-EXPLOSIÓN (1/3) • INICIO CAZADOR / GRADUADAS</b>\n🗓️ <code>{ts_txt}</code>",
        ctx.get("top_verde", []),
        "prioridad_verde_pct",
        "Prioridad",
        incluir_tec=False,
    )
    msg_amarillo = _formatear_bloque_lista(
        f"🟡 <b>PRE-EXPLOSIÓN (2/3) • MADURACIÓN RESORTE</b>\n🗓️ <code>{ts_txt}</code>",
        ctx.get("top_amarillo", []),
        "evolucion_resorte_pct",
        "Resorte",
        incluir_tec=False,
    )
    lista_rojo_tg = ctx.get("top_5_operar") or ctx.get("rojas_precision")[:5] or ctx.get("top_rojo", [])
    msg_rojo = _formatear_bloque_lista(
        f"🔴 <b>PRE-EXPLOSIÓN (3/3) • TOP 5 ROJAS DE PRECISIÓN (ANTES DE EXPLOSIÓN)</b>\n🗓️ <code>{ts_txt}</code>",
        lista_rojo_tg,
        "precision_pct",
        "Precisión",
        incluir_tec=True,
    ) + f"\n<i>{html.escape(reporte.get('diagnostico_ia', ''))}</i>"

    _enviar_telegram(msg_verde)
    _enviar_telegram(msg_amarillo)
    _enviar_telegram(msg_rojo)

    excel_path = ctx.get("excel_pre_path") or EXCEL_PRE_FILE
    _enviar_documento_telegram(
        excel_path,
        f"📎 <b>{html.escape(EXCEL_PRE_FILE)}</b>\n🔄 Corte: <code>{ts_txt}</code> | "
        f"Hojas 0, 7, 8, 11, 12 y 13 sincronizadas ({len(ctx.get('rojas_precision', []))} Rojas antes de explosión | Ganadoras Binance cerradas)."
    )
    return ctx

# ==============================================================================
# 7. ORQUESTADOR EN CADENA
# ==============================================================================
def ejecutar_cadena(pipeline: list, dt_art: datetime) -> dict:
    estado = {"dt_art": dt_art, "mercado_ok": True}
    for paso in pipeline:
        estado = paso(estado)
        if not estado.get("mercado_ok", True):
            break
    return estado

def main():
    dt_art = ahora_art()
    log.info(f"Iniciando cadena bot_pre_explosion V8.4 ({dt_art.strftime('%Y-%m-%d %H:%M:%S')} ART)...")
    pipeline = [
        paso_1_hidratar_registro,
        paso_2_obtener_mercado,
        paso_3_evaluar_verdes_y_perdedoras,
        paso_4_dictamen_ia,
        paso_5_actualizar_excel,
        paso_6_notificar_telegram,
    ]
    ejecutar_cadena(pipeline, dt_art)
    log.info("Cadena bot_pre_explosion V8.4 finalizada correctamente.")

if __name__ == "__main__":
    main()
