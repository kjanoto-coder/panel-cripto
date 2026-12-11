#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bot_pre_explosion.py — ETAPA 2 (V9.7-RELOJ-TOTAL: SINCRONÍA RELOJ TOTAL + AUTOPSIA + DOBLE CARRIL 5M + AUDITORÍA INTEGRAL)
- Mantiene intactas las 20 hojas (0..19), estructuras JSON y envío sincronizado a Telegram.
- 1) Backfill de Precio Inicial = $0 con precio vivo de Binance + reset de ciclo por re-aprobación posterior.
- 2) Seguimiento Obligatorio Post-Aprobación (APROBADA_A_PRE_EXPLOSION / VIA_RAPIDA_VERDE) sin corte de 4 días ni descarte prematuro, e inclusión en monitoreo/evaluación sin exigir etapa ROJO.
- 3) Actualización real de 12_AUTOPSIA_GANADORAS y detección intradía desde 00:00 ART (vela 1d de Binance) con prioridad absoluta en 18_AUTOPSIA_GANADORAS_24H.
- 4) Contador unificado de Ganadoras del Día (desde 00:00 ART) compartido entre 1_RESUMEN_EJECUTIVO, 3_GANADORAS_HOY, 12_AUTOPSIA_GANADORAS, 18_AUTOPSIA_GANADORAS_24H y Telegram.
"""

import json
import math
import os
import re
import html
import glob
import time
import shutil
import logging
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta

import requests
import pandas as pd
import openpyxl

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("bot_pre_explosion")

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL Y VARIABLES DE ENTORNO
# ==============================================================================
VERSION_TAG = "V9.7-RELOJ-TOTAL"
TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
_RAW_TOPIC_ID = (
    os.getenv("TELEGRAM_TOPIC_ID")
    or os.getenv("TOPIC_ID_PRE_EXPLOSION")
    or os.getenv("TELEGRAM_MESSAGE_THREAD_ID")
    or os.getenv("TOPIC_ID_CENTRAL")
    or ""
).strip()
TELEGRAM_TOPIC_ID = _RAW_TOPIC_ID

MAX_WORKERS_BINANCE = max(2, min(12, int(os.getenv("MAX_WORKERS_BINANCE", "8"))))

BINANCE_SPOT_ENDPOINTS = [
    "https://data-api.binance.vision",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api3.binance.com",
    "https://api.binance.com",
]

HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"
EXCEL_CAZADOR_FILE = "HISTORICO_CAZADOR_TACTICO.xlsx"
EXCEL_GANADORAS_FILE = "AUDITORIA_VERDE_GANADORAS.xlsx"

REPORTE_IA_PRE_FILE = "reporte_ia_pre_explosion.json"
HISTORIAL_PATRONES_ROJAS_FILE = "historial_patrones_rojas_completo.json"
EXCEL_PRE_V2_FALLBACK = "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v2.xlsx"
EXCEL_PRE_FILE = (
    os.getenv("AUDIT_EXCEL_PATH")
    or "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v3.xlsx"
).strip()

HOJA_GANADORAS_HIST = "3_GANADORAS_HOY"
HOJA_AUTOPSIA_GANADORAS = "12_AUTOPSIA_GANADORAS"
HOJA_ORDEN_AMARILLAS = "14_HISTORIAL_ORDEN_AMARILLAS"
HOJA_ORDEN_ROJAS = "15_HISTORIAL_ORDEN_ROJAS"
HOJA_PATRONES_CRUCE = "16_PATRONES_GANADORAS_VS_ROJAS"
HOJA_CARRIL2_5M = "17_PREGATILLO_5M_FUTURO"
HOJA_CARRIL1_AUTOPSIA = "18_AUTOPSIA_GANADORAS_24H"
HOJA_CALIBRACION_5M = "19_CALIBRACION_PATRON_5M"

# Reglas operativas, rotación y ciclo de vida
UMBRAL_GRADUACION_E1 = 90.0
UMBRAL_VIA_RAPIDA_VERDE_IA = 95.0
MAX_VAR_24H_ANTES_EXPLOSION = 12.0
MIN_VAR_24H_OPERABLE = -6.0
MAX_PRECIO_SPOT_USD = 100.0
UMBRAL_GANADORA_PCT = 8.0
UMBRAL_EXPLOSION_TP1_PCT = 15.5

# Regla quirúrgica de color AMARILLO: exige paso previo por Cazador Táctico y Pre-Explosión en VERDE
EXIGIR_VERDE_PREVIO_AMARILLA = True

# Objetivos calibrados
STOP_LOSS_PRECISION_PCT = -0.035
STOP_LOSS_MAX_ATR_PCT = -0.065
TP1_MEDIANA_ROJAS_PCT = 0.155
TP2_MEDIA_ROJAS_PCT = 0.235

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
_CACHE_LOCK = threading.Lock()
_CACHE_KLINES_HIST = {}
_CACHE_BTC_1H = {}

# ==============================================================================
# 2. UTILIDADES DE FECHA, FORMATO Y NORMALIZACIÓN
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
        f = float(val)
        return default if (pd.isna(f) or math.isnan(f) or math.isinf(f)) else f
    s = str(val).replace("%", "").replace("+", "").replace("$", "").strip()
    if "," in s and "." not in s:
        s = s.replace(",", ".")
    elif "," in s and "." in s:
        s = s.replace(",", "")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if m:
        try:
            f = float(m.group(0))
            return default if (pd.isna(f) or math.isnan(f) or math.isinf(f)) else f
        except Exception:
            return default
    return default

def _normalizar_pct_100(val, default=65.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    s_raw = str(val).strip()
    if "⭐" in s_raw and "%" not in s_raw:
        if "3" in s_raw:
            return 90.0
        if "2" in s_raw:
            return 65.0
        return 50.0
    v = _a_float_seguro(val, default)
    if 0.0 < v <= 1.0 and "%" not in s_raw:
        return round(v * 100.0, 1)
    return round(min(100.0, max(0.0, v)), 1)

def _a_int_seguro(val, default=0) -> int:
    f = _a_float_seguro(val, float(default))
    try:
        return default if pd.isna(f) else int(round(f))
    except Exception:
        return default

def _valor_celda_seguro(val):
    if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
        return 0.0
    return val

def _guardar_workbook_atomico(wb: openpyxl.Workbook, excel_path: str) -> None:
    for sh_name in wb.sheetnames:
        ws = wb[sh_name]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, float) and (math.isnan(cell.value) or math.isinf(cell.value)):
                    cell.value = 0.0
    tmp_path = f"{excel_path}.tmp"
    wb.save(tmp_path)
    os.replace(tmp_path, excel_path)

def _limpiar_html_seguro(texto: str) -> str:
    s = str(texto or "")
    if len(s) <= 4000:
        return s
    corte = s.rfind("\n", 0, 3920)
    if corte < 1000:
        corte = 3920
    recortado = s[:corte]
    ultimo_lt = recortado.rfind("<")
    ultimo_gt = recortado.rfind(">")
    if ultimo_lt > ultimo_gt:
        recortado = recortado[:ultimo_lt]

    pila = []
    for m in re.finditer(r"<(/?)(b|i|code|pre)(?:\s[^>]*)?>", recortado, flags=re.IGNORECASE):
        es_cierre = bool(m.group(1))
        tag = m.group(2).lower()
        if not es_cierre:
            pila.append(tag)
        elif pila and pila[-1] == tag:
            pila.pop()
    for tag in reversed(pila):
        recortado += f"</{tag}>"
    return recortado + "\n<i>…(mensaje truncado por longitud)</i>"

def _buscar_columna(df: pd.DataFrame, candidatas: tuple):
    if df is None or df.empty:
        return None
    mapa = {str(c).strip().upper(): c for c in df.columns}
    for cand in candidatas:
        if cand.upper() in mapa:
            return mapa[cand.upper()]
    return None

def _etiqueta_color_simple(raw_val: str) -> str:
    s = str(raw_val or "").strip().upper()
    if "ROJ" in s:
        return "ROJA"
    if "AMARILL" in s:
        return "AMARILLA"
    if "VERD" in s:
        return "VERDE"
    return s

def _tiene_subsecuencia(seq_list: list, target: list) -> bool:
    it = iter(seq_list)
    return all(item in it for item in target)

def _calcular_horas_transcurridas(ts_inicio: str, ts_fin: str, default_h: float = 12.0) -> float:
    try:
        dt0 = pd.to_datetime(ts_inicio, errors="coerce")
        dt1 = pd.to_datetime(ts_fin, errors="coerce")
        if pd.notna(dt0) and pd.notna(dt1):
            diff_h = (dt1 - dt0).total_seconds() / 3600.0
            if diff_h >= 0:
                return round(max(0.2, diff_h), 1)
    except Exception:
        pass
    return default_h

def _asegurar_excel_pre_file() -> str:
    necesita_clon = False
    if not os.path.exists(EXCEL_PRE_FILE):
        necesita_clon = True
    else:
        try:
            wb_chk = openpyxl.load_workbook(EXCEL_PRE_FILE, read_only=True)
            hojas = set(wb_chk.sheetnames)
            wb_chk.close()
            if "2_CANDIDATAS_PRE_EXPLOSION" not in hojas:
                necesita_clon = True
        except Exception:
            necesita_clon = True

    if necesita_clon and os.path.exists(EXCEL_PRE_V2_FALLBACK):
        shutil.copy2(EXCEL_PRE_V2_FALLBACK, EXCEL_PRE_FILE)
        log.info(f"Base '{EXCEL_PRE_FILE}' restaurada/clonada desde '{EXCEL_PRE_V2_FALLBACK}'.")
    return EXCEL_PRE_FILE

def _es_aprobada_obligatoria(info_c: dict, r_reg: dict = None) -> bool:
    p_caz = info_c or {}
    r_cur = r_reg or {}
    acc = str(p_caz.get("accion_e1") or r_cur.get("accion_e1") or "").upper()
    return bool(
        p_caz.get("via_rapida_verde")
        or r_cur.get("via_rapida_verde")
        or r_cur.get("seguimiento_obligatorio_aprobada")
        or "APROBADA_A_PRE_EXPLOSION" in acc
        or "VIA_RAPIDA_VERDE" in acc
    )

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
    with _CACHE_LOCK:
        _CACHE_TECNICO.clear()
    spot_activos, tickers_spot, vol_futuros = set(), [], {}
    for base_url in BINANCE_SPOT_ENDPOINTS:
        try:
            res = session.get(f"{base_url}/api/v3/exchangeInfo", timeout=12)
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
    for base_url in BINANCE_SPOT_ENDPOINTS:
        try:
            r = session.get(f"{base_url}/api/v3/ticker/24hr", timeout=15)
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

def _obtener_var_desde_00h_art(session: requests.Session, symbol: str, precio_actual: float, dt_art: datetime) -> dict:
    """
    Calcula la variación real intradía desde la apertura de las 00:00 ART (03:00 UTC)
    usando velas de 1h/1d de Binance.
    """
    out = {
        "ok": False,
        "precio_00h_art": 0.0,
        "max_00h_art": precio_actual,
        "var_00h_pct": 0.0,
        "max_00h_pct": 0.0,
    }
    if not session or precio_actual <= 0:
        return out
    inicio_dia_art = dt_art.replace(hour=0, minute=0, second=0, microsecond=0)
    ms_inicio_dia = int(inicio_dia_art.astimezone(timezone.utc).timestamp() * 1000)

    for base_url in BINANCE_SPOT_ENDPOINTS:
        try:
            r1h = session.get(
                f"{base_url}/api/v3/klines",
                params={"symbol": symbol, "interval": "1h", "startTime": ms_inicio_dia, "limit": 30},
                timeout=7,
            )
            if r1h.status_code == 200 and isinstance(r1h.json(), list) and r1h.json():
                kl = r1h.json()
                p_open = float(kl[0][1])
                p_max = max([float(x[2]) for x in kl] + [precio_actual])
                if p_open > 0:
                    out["ok"] = True
                    out["precio_00h_art"] = round(p_open, 8)
                    out["max_00h_art"] = round(p_max, 8)
                    out["var_00h_pct"] = round(((precio_actual - p_open) / p_open) * 100.0, 2)
                    out["max_00h_pct"] = round(((p_max - p_open) / p_open) * 100.0, 2)
                    return out
        except Exception:
            continue
    return out

def calcular_rsi(cierres: list, p: int = 14) -> float:
    if not cierres or len(cierres) <= p:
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
    if not k15 or len(k15) < 102:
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

    vol_now = max(vols[-1], vols[-2]) if len(vols) >= 2 else vols[-1]
    vol_ma5 = sum(vols[-7:-2]) / 5.0 if len(vols) >= 7 else (sum(vols[-6:-1]) / 5.0 if len(vols) >= 6 else vol_now)
    vol_ratio_15m = round(vol_now / vol_ma5, 3) if vol_ma5 > 0 else 1.0
    vol_txt = _formatear_ratio_vol(vol_ratio_15m)

    techo_12v = max(highs[-14:-2])
    precio_now = closes[-1]
    ruptura_pct = round(((precio_now - techo_12v) / techo_12v) * 100.0, 2) if techo_12v > 0 else 0.0

    cond_nudo = spread_prev_pct <= 2.20
    cond_ma = (ma7_now > ma25_now) and (ma7_now > ma99_now) and (ma7_now > ma7_prev)
    cond_macd = (dif_now > dea_now) and (hist_now > 0) and (hist_now > hist_prev)
    cond_vol_rupt = (vol_ratio_15m >= 1.35) and (0.05 <= ruptura_pct <= 5.50)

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
    with _CACHE_LOCK:
        if symbol in _CACHE_TECNICO:
            return dict(_CACHE_TECNICO[symbol])

    for base_url in BINANCE_SPOT_ENDPOINTS:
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
                o15, cl15 = (float(k15[-1][1]), float(k15[-1][4])) if k15 else (cl1h, cl1h)
                var_1h = round(((cl1h - o1h) / o1h) * 100, 2) if o1h > 0 else 0.0
                var_15m = round(((cl15 - o15) / o15) * 100, 2) if o15 > 0 else 0.0
                rsi_1h = calcular_rsi(c1h, 14)

                rangos_1h = [
                    ((float(x[2]) - float(x[3])) / float(x[4])) * 100.0
                    for x in k1h[-14:]
                    if float(x[4]) > 0
                ]
                atr_1h_pct = round(sum(rangos_1h) / len(rangos_1h), 2) if rangos_1h else 2.2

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
                elif rsi_1h > 68.0:
                    score -= 12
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
                    "atr_1h_pct": atr_1h_pct,
                    "vol_surge": vol_surge,
                    "ob_ratio_live": ob_ratio_live,
                    "pos_rango_1d": pos_rango,
                    "estructura_1d": est_1d,
                    **gatillo_info,
                }
                with _CACHE_LOCK:
                    _CACHE_TECNICO[symbol] = out
                return dict(out)
        except Exception:
            continue
    return {
        "ok": False,
        "score_tecnico": 0,
        "atr_1h_pct": 2.2,
        "gatillo_15m": False,
        "acomodo_parcial_15m": False,
        "macd_alcista_15m": False,
        "spread_ma_pct": 9.99,
        "vol_ratio_15m": 1.0,
        "motivo_15m": "",
    }

# ==============================================================================
# 4. PUENTE UNIFICADO ESPEJO, SNAPSHOT ROJAS Y AUDITORÍA AMARILLAS/ROJAS
# ==============================================================================
def _leer_hoja_limpia(path: str, sheet: str) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    hdr_idx = None
    for idx in range(min(15, len(raw))):
        vals = [str(v).strip().upper() for v in raw.iloc[idx] if pd.notna(v)]
        if any(v in ("MONEDA", "TICKER", "SYMBOL", "BLOQUE", "SETUP", "ID", "RANK", "FECHA") for v in vals):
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

def _leer_celda_pct_excel(ws, row_idx: int, col_idx: int, default: float = 0.0) -> float:
    if not col_idx or col_idx < 1:
        return default
    cell = ws.cell(row=row_idx, column=col_idx)
    val = cell.value
    if val is None or isinstance(val, bool):
        return default
    fmt = str(cell.number_format or "")
    s_val = str(val).strip()
    if isinstance(val, (int, float)):
        f = float(val)
        if math.isnan(f) or math.isinf(f):
            return default
        if "%" in fmt:
            return round(f * 100.0, 2)
        return round(f, 2)
    num = _a_float_seguro(s_val, default)
    return round(num, 2)

def _normalizar_etapa_e1(raw_etapa: str, prob_ia: float) -> str:
    s = str(raw_etapa or "").strip().upper()
    if "INVESTIG" in s:
        return "INVESTIGACION_AMARILLA"
    if "ROJ" in s:
        return "ROJO"
    if "AMARILL" in s:
        return "AMARILLO"
    if "VERD" in s:
        return "VERDE"
    if prob_ia >= UMBRAL_GRADUACION_E1:
        return "ROJO"
    if prob_ia >= 60.0:
        return "AMARILLO"
    return "VERDE"

def _registrar_snapshot_entrada_roja(reg_item: dict, ts_now: str, precio: float, tec: dict, patron: str, checks_ok: int) -> None:
    if not isinstance(reg_item, dict) or not tec or not tec.get("ok"):
        return
    snaps = reg_item.setdefault("snapshots_entrada_roja", [])
    if not snaps:
        snaps.append({
            "ts_entrada_roja": ts_now,
            "precio_entrada_roja": round(float(precio or 0.0), 8),
            "patron_evolucion": patron or "ROJA_DIRECTA",
            "checks_ok": int(checks_ok),
            "ob_ratio": round(float(tec.get("ob_ratio_live", 0.0)), 2),
            "vol_1h": round(float(tec.get("vol_surge", 0.0)), 2),
            "vol_15m": round(float(tec.get("vol_ratio_15m", 0.0)), 3),
            "rsi_1h": round(float(tec.get("rsi_1h", 50.0)), 1),
            "spread_15m": round(float(tec.get("spread_ma_pct", 9.99)), 2),
            "estructura_1d": str(tec.get("estructura_1d") or "Suelo / Base 1d"),
            "max_retorno_post_roja_pct": 0.0,
            "llego_8pct": False,
            "llego_15_5pct": False,
        })
    else:
        s0 = snaps[0]
        p0 = float(s0.get("precio_entrada_roja") or 0.0)
        if p0 > 0 and precio > 0:
            ret_post = round(((precio - p0) / p0) * 100.0, 2)
            prev_max = float(s0.get("max_retorno_post_roja_pct") or 0.0)
            best_m = max(prev_max, ret_post)
            s0["max_retorno_post_roja_pct"] = round(best_m, 2)
            if best_m >= UMBRAL_GANADORA_PCT:
                s0["llego_8pct"] = True
            if best_m >= UMBRAL_EXPLOSION_TP1_PCT:
                s0["llego_15_5pct"] = True

def _cargar_historial_ganadoras_excel(reg_pre: dict, mapa_mkt: dict) -> list:
    registros = []
    vistos_clave = set()

    gan_files = sorted(
        [p for p in glob.glob("AUDITORIA_VERDE_GANADORAS*.xlsx") if not os.path.basename(p).startswith("~$")],
        key=lambda p: -os.path.getmtime(p),
    )
    for ruta_g in gan_files[:1]:
        try:
            wb_g = openpyxl.load_workbook(ruta_g, read_only=True, data_only=True)
            for sh in wb_g.sheetnames:
                ws_g = wb_g[sh]
                hdr_row = None
                col_map = {}
                for r_idx in range(1, min(15, ws_g.max_row + 1)):
                    vals = [str(ws_g.cell(r_idx, c).value or "").strip().upper() for c in range(1, ws_g.max_column + 1)]
                    if any(v in ("MONEDA", "TICKER", "SYMBOL") for v in vals):
                        hdr_row = r_idx
                        for idx_c, v in enumerate(vals, start=1):
                            if v:
                                col_map[v] = idx_c
                        break
                if not hdr_row:
                    continue

                def _find_c(cands):
                    for cand in cands:
                        if cand.upper() in col_map:
                            return col_map[cand.upper()]
                    return None

                col_mon = _find_c(("Moneda", "Ticker", "Symbol", "MONEDA"))
                if not col_mon:
                    continue
                col_pin = _find_c(("Precio Entrada", "Precio Inicial", "Precio Verde", "Precio Base", "PRECIO RADAR", "$ BASE", "Precio Inicio"))
                col_pact = _find_c(("Precio Actual", "Precio Cierre", "Precio Max", "PRECIO GANADORA", "$ ACTUAL", "Precio"))
                col_ret = _find_c(("Retorno %", "Retorno Actual %", "SUBIDA DESDE RADAR %", "Ganancia %", "Var %", "Subida %"))
                col_max = _find_c(("Max Subida %", "Retorno Max %", "SUBIDA DÍA GANADORA %", "Maximo %", "Max %"))
                col_pmax = _find_c(("$ MÁXIMO", "PRECIO MAX", "MÁXIMO $"))
                col_mmes = _find_c(("MÁX MES %", "MAX MES %"))
                col_fec = _find_c(("Fecha Verde", "FECHA RADAR", "1ª FECHA RADAR", "Fecha", "Fecha Ganadora", "Fecha Entrada"))
                col_fgan = _find_c(("Fecha Ganadora", "FECHA GANADORA", "ÚLT. WIN", "Fecha Acierto", "Fecha Explosion"))
                col_dem = _find_c(("Demora", "DÍAS DEMORA (ACIERTO)", "Demora (d)", "Dias"))

                for r_idx in range(hdr_row + 1, ws_g.max_row + 1):
                    raw_mon = ws_g.cell(r_idx, col_mon).value
                    sym, base = _normalizar_sym_base(raw_mon)
                    if not sym:
                        continue
                    p_ent = _a_float_seguro(ws_g.cell(r_idx, col_pin).value if col_pin else 0.0, 0.0)
                    p_act = _a_float_seguro(ws_g.cell(r_idx, col_pact).value if col_pact else 0.0, 0.0)
                    if sym in (mapa_mkt or {}) and float(mapa_mkt[sym].get("precio_f", 0.0)) > 0:
                        p_act = float(mapa_mkt[sym]["precio_f"])

                    if p_ent > 0 and p_act > 0:
                        ret_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2)
                    elif p_act <= 0:
                        ret_pct = 0.0
                    else:
                        ret_pct = _leer_celda_pct_excel(ws_g, r_idx, col_ret, 0.0)

                    max_pct = _leer_celda_pct_excel(ws_g, r_idx, col_max, ret_pct) if col_max else ret_pct

                    pico_hist = 0.0
                    if col_pmax and p_ent > 0:
                        p_max_v = _a_float_seguro(ws_g.cell(r_idx, col_pmax).value, 0.0)
                        if p_max_v > 0:
                            pico_hist = max(pico_hist, round(((p_max_v - p_ent) / p_ent) * 100.0, 2))
                    if col_mmes:
                        m_mes_pct = _leer_celda_pct_excel(ws_g, r_idx, col_mmes, 0.0)
                        if m_mes_pct != 0.0:
                            pico_hist = max(pico_hist, m_mes_pct)

                    max_pct = max(max_pct, ret_pct, pico_hist)

                    f_verde = str(ws_g.cell(r_idx, col_fec).value or "").strip()[:10] if col_fec else ""
                    f_gan = str(ws_g.cell(r_idx, col_fgan).value or f_verde).strip()[:10] if col_fgan else f_verde
                    demora_d = _a_float_seguro(ws_g.cell(r_idx, col_dem).value if col_dem else 0.0, 0.0)

                    clave = (base, f_verde, f_gan, round(max_pct, 1))
                    if clave in vistos_clave:
                        continue
                    vistos_clave.add(clave)

                    r_pre = (reg_pre or {}).get(sym, {})
                    en_pre = bool(r_pre)
                    color_pre = str(r_pre.get("color_actual") or ("VERDE" if r_pre.get("fecha_verde") else "NO_REGISTRADA")).upper()
                    if not f_verde and r_pre.get("fecha_verde"):
                        f_verde = str(r_pre.get("fecha_verde"))[:10]

                    registros.append({
                        "Moneda": base,
                        "Precio Entrada": p_ent,
                        "Precio Actual": p_act,
                        "Retorno %": ret_pct,
                        "Max Subida %": max_pct,
                        "Pico Hist / Mes %": pico_hist,
                        "Win_8Pct": "SI" if max_pct >= UMBRAL_GANADORA_PCT else "NO",
                        "Win_15_5Pct": "SI" if max_pct >= UMBRAL_EXPLOSION_TP1_PCT else "NO",
                        "Fecha Verde": f_verde,
                        "Fecha Ganadora": f_gan,
                        "En_Pre_Explosion": "SÍ" if en_pre else "NO",
                        "Color_Pre_Explosion": color_pre if en_pre else "NO_EN_PRE_EXP",
                        "Demora_Dias": demora_d,
                        "Fuente": sh,
                    })
            wb_g.close()
        except Exception as e:
            log.warning(f"No se pudo leer {ruta_g}: {e}")

    for sym, r_pre in (reg_pre or {}).items():
        if not isinstance(r_pre, dict):
            continue
        est = str(r_pre.get("estado") or "").upper()
        max_g = _a_float_seguro(r_pre.get("max_ganancia_pct") or r_pre.get("retorno_max_pct"), 0.0)
        if "GANADOR" not in est and max_g < UMBRAL_GANADORA_PCT:
            continue
        _, base = _normalizar_sym_base(sym)
        if not base:
            continue
        f_verde = str(r_pre.get("fecha_verde") or "")[:10]
        f_gan = str(r_pre.get("fecha_ganadora") or f_verde)[:10]
        clave = (base, f_verde, f_gan, round(max_g, 1))
        if clave in vistos_clave:
            continue
        vistos_clave.add(clave)
        p_ent = _a_float_seguro(r_pre.get("precio_verde") or r_pre.get("precio_inicial_ref"), 0.0)
        p_act = float((mapa_mkt or {}).get(sym, {}).get("precio_f", 0.0)) or p_ent
        ret_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2) if (p_ent > 0 and p_act > 0) else max_g
        best_max = max(max_g, ret_pct)
        registros.append({
            "Moneda": base,
            "Precio Entrada": p_ent,
            "Precio Actual": p_act,
            "Retorno %": ret_pct,
            "Max Subida %": best_max,
            "Pico Hist / Mes %": 0.0,
            "Win_8Pct": "SI" if best_max >= UMBRAL_GANADORA_PCT else "NO",
            "Win_15_5Pct": "SI" if best_max >= UMBRAL_EXPLOSION_TP1_PCT else "NO",
            "Fecha Verde": f_verde,
            "Fecha Ganadora": f_gan,
            "En_Pre_Explosion": "SÍ",
            "Color_Pre_Explosion": str(r_pre.get("color_actual") or "VERDE").upper(),
            "Demora_Dias": _a_float_seguro(r_pre.get("demora_dias"), 0.0),
            "Fuente": "historial_ganadoras.json",
        })

    registros.sort(key=lambda x: (str(x.get("Fecha Ganadora") or x.get("Fecha Verde") or ""), x.get("Max Subida %", 0.0)), reverse=True)
    return registros

def _registrar_consagracion_en_excel_ganadoras(
    base: str,
    p_ent: float,
    p_act: float,
    max_pct: float,
    fecha_verde: str,
    fecha_ganadora: str,
) -> None:
    gan_files = sorted(
        [p for p in glob.glob("AUDITORIA_VERDE_GANADORAS*.xlsx") if not os.path.basename(p).startswith("~$")],
        key=lambda p: -os.path.getmtime(p),
    )
    ruta_g = gan_files[0] if gan_files else EXCEL_GANADORAS_FILE
    try:
        if os.path.exists(ruta_g):
            wb_g = openpyxl.load_workbook(ruta_g)
            ws_g = wb_g[wb_g.sheetnames[0]]
        else:
            wb_g = openpyxl.Workbook()
            ws_g = wb_g.active
            ws_g.title = "GANADORAS_CONSAGRADAS"
            headers_init = [
                "Moneda", "Precio Entrada", "Precio Actual", "Retorno %",
                "Max Subida %", "Fecha Verde", "Fecha Ganadora"
            ]
            for c_i, h_i in enumerate(headers_init, start=1):
                ws_g.cell(1, c_i, h_i)

        hdr_row = 1
        col_mon, col_pin, col_pact, col_ret, col_max, col_fv, col_fg = 1, 2, 3, 4, 5, 6, 7
        for r in range(1, min(10, ws_g.max_row + 1)):
            vals = [str(ws_g.cell(r, c).value or "").strip().upper() for c in range(1, ws_g.max_column + 1)]
            if any(v in ("MONEDA", "TICKER", "SYMBOL") for v in vals):
                hdr_row = r
                for idx_c, v in enumerate(vals, start=1):
                    if v in ("MONEDA", "TICKER", "SYMBOL"):
                        col_mon = idx_c
                    elif any(k in v for k in ("PRECIO ENTRADA", "PRECIO INICIAL", "PRECIO VERDE", "PRECIO RADAR", "$ BASE")):
                        col_pin = idx_c
                    elif any(k in v for k in ("PRECIO ACTUAL", "PRECIO GANADORA", "$ ACTUAL")):
                        col_pact = idx_c
                    elif "RETORNO" in v or "SUBIDA DESDE" in v:
                        col_ret = idx_c
                    elif "MAX" in v or "SUBIDA DÍA" in v:
                        col_max = idx_c
                    elif "FECHA VERDE" in v or "FECHA RADAR" in v:
                        col_fv = idx_c
                    elif "FECHA GANADORA" in v or "WIN" in v:
                        col_fg = idx_c
                break

        ret_act = round(((p_act - p_ent) / p_ent) * 100.0, 2) if (p_ent > 0 and p_act > 0) else max_pct
        target_row = None
        for r in range(hdr_row + 1, ws_g.max_row + 1):
            m_val = str(ws_g.cell(r, col_mon).value or "").strip().upper()
            f_val = str(ws_g.cell(r, col_fg).value or "").strip()[:10]
            if m_val == base.upper() and (not f_val or f_val == fecha_ganadora[:10]):
                target_row = r
                break

        if target_row is None:
            target_row = ws_g.max_row + 1
            ws_g.cell(target_row, col_mon, base.upper())
            if p_ent > 0:
                ws_g.cell(target_row, col_pin, round(p_ent, 8))
            ws_g.cell(target_row, col_fv, fecha_verde or fecha_ganadora)
            ws_g.cell(target_row, col_fg, fecha_ganadora)

        if p_act > 0:
            ws_g.cell(target_row, col_pact, round(p_act, 8))
        ws_g.cell(target_row, col_ret, round(ret_act, 2))
        prev_m = _a_float_seguro(ws_g.cell(target_row, col_max).value, 0.0)
        ws_g.cell(target_row, col_max, round(max(prev_m, max_pct), 2))
        _guardar_workbook_atomico(wb_g, ruta_g)
        log.info(f"🏆 Consagración sincronizada en '{ruta_g}': {base} (+{max_pct:.2f}%).")
    except Exception as e:
        log.debug(f"No se pudo escribir consagración de {base} en {ruta_g}: {e}")

def _preparar_registro_maestro(df_reg: pd.DataFrame) -> pd.DataFrame:
    if df_reg is None or df_reg.empty:
        return pd.DataFrame()
    col_mon_r = _buscar_columna(df_reg, ("Moneda", "Ticker", "Symbol"))
    col_fec_r = _buscar_columna(df_reg, ("Fecha",))
    col_hor_r = _buscar_columna(df_reg, ("Hora",))
    col_cat_r = _buscar_columna(df_reg, ("Catalogación", "Etapa"))
    if not col_mon_r or not col_cat_r:
        return pd.DataFrame()

    work = df_reg.copy()
    work["Moneda_clean"] = work[col_mon_r].astype(str).str.strip().str.upper()
    work["hora_clean"] = work[col_hor_r].astype(str).str.strip().str[:5] if col_hor_r else ""
    dt_fec = pd.to_datetime(work[col_fec_r], errors="coerce") if col_fec_r else pd.Series([pd.NaT] * len(work))
    fec_str = dt_fec.dt.strftime("%Y-%m-%d").fillna(work[col_fec_r].astype(str).str[:10] if col_fec_r else "")
    work["fecha_clean"] = fec_str
    work["ts_orden"] = pd.to_datetime(
        fec_str + " " + work["hora_clean"].replace("", "00:00"),
        errors="coerce",
    )
    work["cat_s"] = work[col_cat_r].apply(_etiqueta_color_simple)
    sort_cols = ["Moneda_clean", "ts_orden"] + (["ID"] if "ID" in work.columns else [])
    return work.sort_values(sort_cols, kind="mergesort").reset_index(drop=True)

def _construir_historial_orden_amarillas(df_reg: pd.DataFrame, reg_prev: dict) -> dict:
    auditoria = {}
    work = _preparar_registro_maestro(df_reg)
    if work.empty:
        return auditoria

    monedas_ama = sorted(work[work["cat_s"] == "AMARILLA"]["Moneda_clean"].unique())
    for m in monedas_ama:
        sym, base = _normalizar_sym_base(m)
        if not sym:
            continue
        sub = work[work["Moneda_clean"] == m]
        cats = sub["cat_s"].tolist()
        fechas = sub["fecha_clean"].tolist()
        horas = sub["hora_clean"].tolist()

        idx_prim_ama = cats.index("AMARILLA")
        tuvo_verde_antes_caz = any(c == "VERDE" for c in cats[:idx_prim_ama])
        tuvo_verde_en_caz = any(c == "VERDE" for c in cats)
        paso_a_roja = "ROJA" in cats

        r_prev = reg_prev.get(sym, {}) if isinstance(reg_prev, dict) else {}
        tuvo_verde_pre_exp = bool(
            r_prev.get("paso_por_verde_pre_explosion")
            or r_prev.get("fecha_verde")
            or _etiqueta_color_simple(r_prev.get("color_verde_previo")) == "VERDE"
        )

        comp = []
        for c in cats:
            if not comp or comp[-1] != c:
                comp.append(c)

        if tuvo_verde_antes_caz:
            clasif_hist = "VALIDA_VERDE_PREVIO"
            procedencia = "Pasó por VERDE antes de 1ra AMARILLA"
        elif cats[0] == "AMARILLA":
            clasif_hist = "INVESTIGACION_DIRECTA_AMARILLA"
            procedencia = "Apareció directo en AMARILLA (sin registro previo)"
        else:
            clasif_hist = "INVESTIGACION_DESDE_ROJA"
            procedencia = "Vino desde ROJA hacia AMARILLA (sin VERDE previo)"

        cumple_regla_nueva = bool(tuvo_verde_antes_caz and (tuvo_verde_en_caz or tuvo_verde_pre_exp))
        regla_nueva_txt = (
            "CUMPLIDA (Cazador Táctico + Pre-Explosión VERDE)"
            if cumple_regla_nueva
            else "INVESTIGACION_AMARILLA (sin paso previo por VERDE en E1 y E2)"
        )

        auditoria[sym] = {
            "Moneda": base,
            "Clasificacion_Historial": clasif_hist,
            "Procedencia": procedencia,
            "Paso_Por_Verde_En_Cazador": "SI" if tuvo_verde_en_caz else "NO",
            "Verde_Antes_1ra_Ama": "SI" if tuvo_verde_antes_caz else "NO",
            "Paso_Por_Verde_Pre_Explosion": "SI" if tuvo_verde_pre_exp else "NO",
            "Paso_A_Roja": "SI" if paso_a_roja else "NO",
            "Estado_Resultado": "PENDIENTE",
            "Retorno_Actual_Pct": 0.0,
            "Retorno_Maximo_Pct": 0.0,
            "Ganadora_8Pct": "NO",
            "Ganadora_15_5Pct": "NO",
            "Cumple_Regla_Nueva": cumple_regla_nueva,
            "Regla_Nueva_Amarilla": regla_nueva_txt,
            "Total_Regs": int(len(sub)),
            "1ra_Fecha": fechas[0] if fechas else "",
            "1ra_Cat": cats[0] if cats else "",
            "1ra_Ama_Fecha": fechas[idx_prim_ama] if idx_prim_ama < len(fechas) else "",
            "Ult_Fecha": fechas[-1] if fechas else "",
            "Ult_Hora": horas[-1] if horas else "",
            "Ult_Cat": cats[-1] if cats else "",
            "Secuencia_Etapas": " -> ".join(comp),
        }

    return auditoria

def _construir_historial_orden_rojas(df_reg: pd.DataFrame, reg_prev: dict = None) -> dict:
    auditoria_rojas = {}
    work = _preparar_registro_maestro(df_reg)
    if work.empty:
        return auditoria_rojas

    monedas_rojas = sorted(work[work["cat_s"] == "ROJA"]["Moneda_clean"].unique())
    for m in monedas_rojas:
        sym, base = _normalizar_sym_base(m)
        if not sym:
            continue
        sub = work[work["Moneda_clean"] == m]
        cats = sub["cat_s"].tolist()
        fechas = sub["fecha_clean"].tolist()
        horas = sub["hora_clean"].tolist()

        comp = []
        for c in cats:
            if not comp or comp[-1] != c:
                comp.append(c)

        idx_1ra_roja = cats.index("ROJA")
        tiene_verde = "VERDE" in cats
        tiene_ama = "AMARILLA" in cats
        completo_var = _tiene_subsecuencia(cats, ["VERDE", "AMARILLA", "ROJA"])
        paso_ama_roja = _tiene_subsecuencia(cats, ["AMARILLA", "ROJA"])
        paso_verde_roja = _tiene_subsecuencia(cats, ["VERDE", "ROJA"])

        if completo_var:
            patron, accion, prio_ord = "3_PROCESOS (V->A->R)", "PRIORIDAD_ROJA_VALIDA", 0
        elif paso_ama_roja:
            patron, accion, prio_ord = "ROJA_DESDE_AMARILLA (A->R)", "SEGUIMIENTO_ROJA_CON_RESORTE", 1
        elif paso_verde_roja:
            patron, accion, prio_ord = "ROJA_DESDE_VERDE (V->R)", "ROJA_ESCALADA_2_PASOS", 2
        elif len(cats) >= 2:
            patron, accion, prio_ord = "ROJA_DIRECTA_CON_ROTACION", "VALIDAR_GATILLO_15M", 3
        else:
            patron, accion, prio_ord = "INVESTIGACION_ROJA_DIRECTA", "OBSERVACION_1_REGISTRO", 4

        snaps = (reg_prev or {}).get(sym, {}).get("snapshots_entrada_roja") or []
        s0 = snaps[0] if snaps else {}

        auditoria_rojas[sym] = {
            "prio_ord": prio_ord,
            "Moneda": base,
            "Patron_Evolucion": patron,
            "Accion_Operativa": accion,
            "Completo_3_Procesos": "SI" if completo_var else "NO",
            "Paso_Por_Verde": "SI" if tiene_verde else "NO",
            "Paso_Por_Amarilla": "SI" if tiene_ama else "NO",
            "Estado_Resultado": "PENDIENTE",
            "Retorno_Actual_Pct": 0.0,
            "Retorno_Maximo_Pct": 0.0,
            "Ganadora_8Pct": "NO",
            "Ganadora_15_5Pct": "NO",
            "Snap_OB": s0.get("ob_ratio", ""),
            "Snap_Vol1h": s0.get("vol_1h", ""),
            "Snap_Vol15m": s0.get("vol_15m", ""),
            "Snap_RSI1h": s0.get("rsi_1h", ""),
            "Snap_Spread15m": s0.get("spread_15m", ""),
            "Total_Regs": int(len(sub)),
            "Veces_Roja": int(cats.count("ROJA")),
            "1ra_Fecha": fechas[0] if fechas else "",
            "1ra_Cat": cats[0] if cats else "",
            "1ra_Roja_Fecha": fechas[idx_1ra_roja] if idx_1ra_roja < len(fechas) else "",
            "Ult_Fecha": fechas[-1] if fechas else "",
            "Ult_Hora": horas[-1] if horas else "",
            "Ult_Cat": cats[-1] if cats else "",
            "Secuencia_Etapas": " -> ".join(comp),
        }

    return auditoria_rojas

def _construir_memoria_radar_60d(df_reg: pd.DataFrame) -> dict:
    """
    Construye un índice histórico por moneda (30-60d+) desde 3_REGISTRO_MAESTRO
    para detectar monedas que fueron etiquetadas INVALIDADA/DESCARTADA pero tenían
    apariciones previas y rebotes en piso.
    """
    memoria = {}
    work = _preparar_registro_maestro(df_reg)
    if work.empty:
        return memoria
    col_ent_r = _buscar_columna(work, ("Entrega a Pre-Explosión (Ley 1)", "Entrega Pre-Explosión"))
    col_mot_r = _buscar_columna(work, ("Motivo / Diagnóstico 6 Leyes", "Diagnóstico 6 Leyes"))
    col_pin_r = _buscar_columna(work, ("Precio Inicial ($)",))

    for m, sub in work.groupby("Moneda_clean"):
        sym, base = _normalizar_sym_base(m)
        if not sym:
            continue
        ent_vals = sub[col_ent_r].astype(str).str.upper().tolist() if col_ent_r else []
        mot_vals = sub[col_mot_r].astype(str).str.upper().tolist() if col_mot_r else []
        fechas = [f for f in sub["fecha_clean"].tolist() if f]
        precios = [_a_float_seguro(v, 0.0) for v in sub[col_pin_r].tolist()] if col_pin_r else []
        precios_ok = [p for p in precios if p > 0]

        fue_invalidada = any("INVALID" in e or "DESCART" in e for e in ent_vals) or any("INVALID" in x for x in mot_vals)
        ult_ent = ent_vals[-1] if ent_vals else ""
        ult_invalidada = ("INVALID" in ult_ent or "DESCART" in ult_ent)
        p_1ra = precios_ok[0] if precios_ok else 0.0
        p_ult = precios_ok[-1] if precios_ok else 0.0
        var_desde_1ra = round(((p_ult - p_1ra) / p_1ra) * 100.0, 2) if (p_1ra > 0 and p_ult > 0) else 0.0

        memoria[sym] = {
            "base": base,
            "apariciones_reg": int(len(sub)),
            "fechas_unicas": sorted(set(fechas)),
            "1ra_fecha_reg": fechas[0] if fechas else "",
            "ult_fecha_reg": fechas[-1] if fechas else "",
            "fue_invalidada": fue_invalidada,
            "ult_invalidada": ult_invalidada,
            "precio_1ra_alerta": p_1ra,
            "precio_ult_alerta": p_ult,
            "var_desde_1ra_pct": var_desde_1ra,
        }
    return memoria

def _enriquecer_auditorias_con_resultados(
    aud_ama: dict,
    aud_roj: dict,
    reg: dict,
    mapa_mkt: dict,
    excel_path: str,
    ganadoras_hist: list = None,
) -> None:
    estados_map = {}

    if os.path.exists(excel_path):
        try:
            wb_r = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
            if "7_AUDITORIA_ESTADOS_Y_ROTACION" in wb_r.sheetnames:
                ws7 = wb_r["7_AUDITORIA_ESTADOS_Y_ROTACION"]
                for r_idx in range(11, ws7.max_row + 1):
                    mon_v = ws7.cell(r_idx, 2).value
                    if not mon_v:
                        continue
                    sym, _ = _normalizar_sym_base(mon_v)
                    if not sym:
                        continue
                    est_txt = str(ws7.cell(r_idx, 4).value or "PENDIENTE").strip().upper()
                    ret_act_pct = _leer_celda_pct_excel(ws7, r_idx, 6, 0.0)
                    ret_max_pct = _leer_celda_pct_excel(ws7, r_idx, 7, ret_act_pct)
                    estados_map[sym] = {
                        "estado": est_txt,
                        "ret_act_pct": ret_act_pct,
                        "ret_max_pct": max(ret_max_pct, ret_act_pct),
                    }
            wb_r.close()
        except Exception as e:
            log.debug(f"No se pudo leer estados históricos desde {excel_path}: {e}")

    for item_g in (ganadoras_hist or []):
        sym, _ = _normalizar_sym_base(item_g.get("Moneda"))
        if not sym:
            continue
        max_g = _a_float_seguro(item_g.get("Max Subida %"), 0.0)
        ret_g = _a_float_seguro(item_g.get("Retorno %"), max_g)
        prev = estados_map.get(sym, {"estado": "PENDIENTE", "ret_act_pct": 0.0, "ret_max_pct": 0.0})
        best_max = max(prev["ret_max_pct"], max_g)
        estados_map[sym] = {
            "estado": "GANADORA" if best_max >= UMBRAL_GANADORA_PCT else (prev["estado"] or "PENDIENTE"),
            "ret_act_pct": round(ret_g if ret_g != 0.0 else prev["ret_act_pct"], 2),
            "ret_max_pct": round(best_max, 2),
        }

    for sym, r_reg in (reg or {}).items():
        if not isinstance(r_reg, dict):
            continue
        est_r = str(r_reg.get("estado") or "").strip().upper()
        p_ini = _a_float_seguro(r_reg.get("precio_verde") or r_reg.get("precio_inicial_ref"), 0.0)
        p_live = float((mapa_mkt or {}).get(sym, {}).get("precio_f", 0.0))
        ret_live = round(((p_live - p_ini) / p_ini) * 100.0, 2) if (p_ini > 0 and p_live > 0) else 0.0
        ret_m_reg = _a_float_seguro(r_reg.get("max_ganancia_pct") or r_reg.get("retorno_max_pct"), 0.0)
        snaps = r_reg.get("snapshots_entrada_roja") or []
        ret_snap = _a_float_seguro(snaps[0].get("max_retorno_post_roja_pct"), 0.0) if snaps else 0.0
        prev = estados_map.get(sym, {"estado": "PENDIENTE", "ret_act_pct": 0.0, "ret_max_pct": 0.0})
        best_max = max(prev["ret_max_pct"], ret_m_reg, ret_live, ret_snap)
        best_act = ret_live if ret_live != 0.0 else prev["ret_act_pct"]
        es_gan = (best_max >= UMBRAL_GANADORA_PCT) or ("GANADOR" in est_r and best_max >= UMBRAL_GANADORA_PCT)
        estados_map[sym] = {
            "estado": "GANADORA" if es_gan else (prev["estado"] if "GANADOR" not in prev["estado"] else "PENDIENTE"),
            "ret_act_pct": round(best_act, 2),
            "ret_max_pct": round(best_max, 2),
        }

    for dic_aud in (aud_ama, aud_roj):
        for sym, item in (dic_aud or {}).items():
            st = estados_map.get(sym)
            if st:
                es_gan = st["ret_max_pct"] >= UMBRAL_GANADORA_PCT
                es_tp1 = st["ret_max_pct"] >= UMBRAL_EXPLOSION_TP1_PCT
                item["Estado_Resultado"] = "GANADORA" if es_gan else (st["estado"] if st["estado"] != "GANADORA" else "PENDIENTE")
                if "Retorno_Actual_Pct" in item:
                    item["Retorno_Actual_Pct"] = st["ret_act_pct"]
                item["Retorno_Maximo_Pct"] = st["ret_max_pct"]
                item["Ganadora_8Pct"] = "SI" if es_gan else "NO"
                item["Ganadora_15_5Pct"] = "SI" if es_tp1 else "NO"

def _upsert_puente(puente: dict, sym: str, base: str, **kwargs) -> None:
    prob_v = _normalizar_pct_100(kwargs.get("prob_ia_e1"), 65.0)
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
    grad_flag = bool(kwargs.get("graduada_90") or et_norm == "ROJO" or prob_v >= UMBRAL_GRADUACION_E1)
    en_activo = bool(kwargs.get("en_radar_activo_e1", False))
    en_caz = bool(kwargs.get("en_cazador", False))
    acc_str = str(kwargs.get("accion_e1") or "").strip()
    via_rap_v = bool(
        kwargs.get("via_rapida_verde", False)
        or "APROBADA_A_PRE_EXPLOSION" in acc_str.upper()
        or "VIA_RAPIDA_VERDE" in acc_str.upper()
    )
    prio_e2 = bool(kwargs.get("prioridad_etapa2_hoy", False) or via_rap_v)
    es_fuente_live = bool(kwargs.get("fuente_live_cazador", False))
    f_e1 = str(kwargs.get("fecha_e1") or "")[:10]
    paso_verde_caz = bool(kwargs.get("paso_por_verde_cazador", False) or et_norm == "VERDE")
    roja_emb_caz = bool(kwargs.get("roja_embudo_cazador", False))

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
            "accion_e1": acc_str,
            "ob_ratio_e1": ob_v,
            "fib_e1": fib_v,
            "rep_e1": rep_v,
            "rep_hist_e1": rep_v,
            "wins_hist_e1": wins_v,
            "wins_mes_actual": wins_mes_v,
            "fecha_e1": f_e1,
            "fecha_primera_e1": f_e1,
            "en_radar_activo_e1": en_activo or via_rap_v,
            "en_cazador": en_caz,
            "graduada_90": grad_flag,
            "prioridad_etapa2_hoy": prio_e2,
            "fuente_live_cazador": es_fuente_live,
            "paso_por_verde_cazador": paso_verde_caz,
            "via_rapida_verde": via_rap_v,
            "roja_embudo_cazador": roja_emb_caz,
        }
    else:
        it = puente[sym]
        if es_fuente_live:
            it["etapa_e1"] = et_norm
            it["prob_ia_e1"] = prob_v
            it["fuente_live_cazador"] = True
            it["en_radar_activo_e1"] = en_activo or via_rap_v
        elif not it.get("fuente_live_cazador"):
            it["etapa_e1"] = et_norm
            it["prob_ia_e1"] = prob_v
            if en_activo or via_rap_v:
                it["en_radar_activo_e1"] = True

        if paso_verde_caz:
            it["paso_por_verde_cazador"] = True
        if via_rap_v:
            it["via_rapida_verde"] = True
            it["en_radar_activo_e1"] = True
            it["prioridad_etapa2_hoy"] = True
        if roja_emb_caz:
            it["roja_embudo_cazador"] = True
        if acc_str and not it.get("accion_e1"):
            it["accion_e1"] = acc_str
        it["ob_ratio_e1"] = max(it["ob_ratio_e1"], ob_v)
        it["rep_e1"] = max(it["rep_e1"], rep_v)
        it["rep_hist_e1"] = max(it.get("rep_hist_e1", 1), rep_v)
        it["wins_hist_e1"] = max(it.get("wins_hist_e1", 0), wins_v)
        it["wins_mes_actual"] = max(it.get("wins_mes_actual", 0), wins_mes_v)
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
        if f_e1:
            if not it["fecha_primera_e1"] or f_e1 < it["fecha_primera_e1"]:
                it["fecha_primera_e1"] = f_e1
            if f_e1 >= (it.get("fecha_e1") or ""):
                it["fecha_e1"] = f_e1
        if kwargs.get("dictamen_e1"):
            it["dictamen_e1"] = str(kwargs.get("dictamen_e1")).strip()

def cargar_puente_cazador_tactico(fecha_hoy: str, reg_prev: dict = None) -> tuple:
    puente = {}
    cazador_unificado_rows = []
    radar_live_syms = set()
    auditoria_amarillas = {}
    auditoria_rojas = {}
    memoria_radar_60d = {}

    caz_files = sorted(
        [p for p in glob.glob("HISTORICO_CAZADOR_TACTICO*.xlsx") if not os.path.basename(p).startswith("~$")],
        key=lambda p: -os.path.getmtime(p),
    )
    ruta_caz_top = caz_files[0] if caz_files else ""
    mtime_caz = os.path.getmtime(ruta_caz_top) if ruta_caz_top and os.path.exists(ruta_caz_top) else 0.0
    mtime_json = os.path.getmtime(REPORTE_IA_TACTICO_FILE) if os.path.exists(REPORTE_IA_TACTICO_FILE) else 0.0
    json_mas_fresco = bool(mtime_json > (mtime_caz + 5.0))

    if os.path.exists(REPORTE_IA_TACTICO_FILE):
        try:
            with open(REPORTE_IA_TACTICO_FILE, "r", encoding="utf-8") as f:
                rt = json.load(f)
            if isinstance(rt, dict):
                for lista_k in ("prioridad_etapa2", "seguimiento_semanal", "radar_activo", "candidatas"):
                    es_prio = lista_k == "prioridad_etapa2"
                    for it in rt.get(lista_k) or []:
                        if not isinstance(it, dict):
                            continue
                        sym, base = _normalizar_sym_base(it.get("symbol") or it.get("moneda") or it.get("base"))
                        if not sym:
                            continue
                        etapa_raw = it.get("etapa") or it.get("catalogacion") or it.get("color") or ""
                        prob_v = _normalizar_pct_100(it.get("prob_ia") or it.get("blindaje_pct"), 65.0)
                        p_ini_rt = _a_float_seguro(it.get("precio_inicio") or it.get("precio_entrada"), 0.0)
                        p_act_rt = _a_float_seguro(it.get("precio_actual") or it.get("precio"), 0.0)
                        et_norm_rt = _normalizar_etapa_e1(etapa_raw, prob_v)
                        acc_rt = str(it.get("accion") or ("GRADUADA_ETAPA_2" if es_prio else "SEGUIMIENTO_E1")).strip()
                        via_rap_rt = bool(
                            (et_norm_rt == "VERDE" and prob_v >= UMBRAL_VIA_RAPIDA_VERDE_IA)
                            or "APROBADA_A_PRE_EXPLOSION" in acc_rt.upper()
                            or "VIA_RAPIDA_VERDE" in acc_rt.upper()
                        )
                        if json_mas_fresco or via_rap_rt:
                            radar_live_syms.add(sym)
                        _upsert_puente(
                            puente, sym, base,
                            etapa_e1=etapa_raw,
                            prob_ia_e1=prob_v,
                            precio_e1=p_ini_rt,
                            precio_actual_e1=p_act_rt,
                            estructura_1d_e1=it.get("estructura_1d") or "Suelo / Base 1d",
                            ventana_e1=it.get("ventana") or it.get("ventana_tiempo_est") or "2-4 días",
                            dictamen_e1=it.get("dictamen") or "",
                            accion_e1=acc_rt,
                            ob_ratio_e1=_a_float_seguro(it.get("ob_ratio"), 1.15),
                            fib_e1=_a_float_seguro(it.get("fib_30d") or it.get("fibonacci"), 0.5),
                            rep_e1=_a_int_seguro(it.get("recurrencia") or it.get("apariciones"), 1),
                            fecha_e1=str(it.get("fecha") or fecha_hoy)[:10],
                            en_radar_activo_e1=bool(json_mas_fresco or via_rap_rt),
                            en_cazador=True,
                            graduada_90=bool(es_prio or it.get("graduada") or et_norm_rt == "ROJO"),
                            prioridad_etapa2_hoy=bool(es_prio or via_rap_rt),
                            fuente_live_cazador=json_mas_fresco,
                            paso_por_verde_cazador=(_etiqueta_color_simple(etapa_raw) == "VERDE"),
                            via_rapida_verde=via_rap_rt,
                        )
        except Exception as e:
            log.warning(f"Error leyendo {REPORTE_IA_TACTICO_FILE}: {e}")

    for ruta_caz in caz_files[:1]:
        try:
            xls = pd.ExcelFile(ruta_caz)
            hojas = set(xls.sheet_names)
            excel_mas_fresco = not json_mas_fresco

            verdes_hist_caz = set()
            if "3_REGISTRO_MAESTRO" in hojas:
                df_reg = _leer_hoja_limpia(ruta_caz, "3_REGISTRO_MAESTRO")
                auditoria_amarillas = _construir_historial_orden_amarillas(df_reg, reg_prev or {})
                auditoria_rojas = _construir_historial_orden_rojas(df_reg, reg_prev or {})
                memoria_radar_60d = _construir_memoria_radar_60d(df_reg)
                col_mon_r = _buscar_columna(df_reg, ("Moneda", "Ticker", "Symbol"))
                col_cat_r = _buscar_columna(df_reg, ("Catalogación", "Etapa"))
                if col_mon_r and col_cat_r:
                    for _, r_h in df_reg.iterrows():
                        if _etiqueta_color_simple(r_h.get(col_cat_r)) == "VERDE":
                            s_h, _ = _normalizar_sym_base(r_h.get(col_mon_r))
                            if s_h:
                                verdes_hist_caz.add(s_h)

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
                col_ob = _buscar_columna(df_act, ("OB RATIO", "OB"))
                col_ven = _buscar_columna(df_act, ("VENTANA SIMILITUD", "VENTANA"))

                if col_mon:
                    for _, row in df_act.iterrows():
                        sym, base = _normalizar_sym_base(row.get(col_mon))
                        if not sym:
                            continue
                        radar_live_syms.add(sym)
                        etapa_col_val = row.get(col_etapa) if col_etapa else ""
                        prob_raw = _normalizar_pct_100(row.get(col_prob) if col_prob else None, 65.0)
                        dictamen = str(row.get(col_dict) or "").strip() if col_dict else ""
                        accion = str(row.get(col_accion) or "").strip() if col_accion else ""
                        et_norm_act = _normalizar_etapa_e1(etapa_col_val, prob_raw)
                        via_rap_act = bool(
                            (et_norm_act == "VERDE" and prob_raw >= UMBRAL_VIA_RAPIDA_VERDE_IA)
                            or "APROBADA_A_PRE_EXPLOSION" in accion.upper()
                            or "VIA_RAPIDA_VERDE" in accion.upper()
                        )
                        es_prio_e2 = (
                            via_rap_act
                            or "PRIORIDAD_ETAPA_2" in accion.upper()
                            or "OPERAR_ESCALADA" in accion.upper()
                            or "PRIORIDAD_A_SEMANAL" in accion.upper()
                        )
                        ob_col = _a_float_seguro(row.get(col_ob), 0.0) if col_ob else 0.0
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
                            etapa_e1=etapa_col_val,
                            prob_ia_e1=prob_raw,
                            precio_e1=p_ini_e1,
                            precio_actual_e1=p_act_e1,
                            estructura_1d_e1=(row.get(col_est1d) if col_est1d else None) or "Suelo / Base 1d",
                            ventana_e1=(row.get(col_ven) if col_ven else None) or "2-4 días",
                            dictamen_e1=dictamen,
                            accion_e1=accion,
                            ob_ratio_e1=ob_ratio,
                            fib_e1=fib_val,
                            rep_e1=rep_e1,
                            fecha_e1=fecha_hoy,
                            en_radar_activo_e1=True,
                            en_cazador=True,
                            graduada_90=bool(et_norm_act == "ROJO" or "GRADUADA" in accion.upper()),
                            prioridad_etapa2_hoy=es_prio_e2,
                            fuente_live_cazador=excel_mas_fresco,
                            paso_por_verde_cazador=(sym in verdes_hist_caz or _etiqueta_color_simple(etapa_col_val) == "VERDE"),
                            via_rapida_verde=via_rap_act,
                        )

            if "3_REGISTRO_MAESTRO" in hojas:
                df_reg = _leer_hoja_limpia(ruta_caz, "3_REGISTRO_MAESTRO")
                col_mon_r = _buscar_columna(df_reg, ("Moneda", "Ticker", "Symbol"))
                col_fec_r = _buscar_columna(df_reg, ("Fecha",))
                col_hor_r = _buscar_columna(df_reg, ("Hora",))
                col_cat_r = _buscar_columna(df_reg, ("Catalogación", "Etapa"))
                col_eta_r = _buscar_columna(df_reg, ("Etapa / Blindaje", "Prob. IA (%)", "Blindaje (%)"))
                col_pin_r = _buscar_columna(df_reg, ("Precio Inicial ($)",))
                col_e1d_r = _buscar_columna(df_reg, ("Estructura 1D",))
                col_ent_r = _buscar_columna(df_reg, ("Entrega a Pre-Explosión (Ley 1)", "Entrega Pre-Explosión"))
                col_mot_r = _buscar_columna(df_reg, ("Motivo / Diagnóstico 6 Leyes", "Diagnóstico 6 Leyes"))
                col_ven_r = _buscar_columna(df_reg, ("Ventana Tiempo Subida (Similitud)",))
                col_fib_r = _buscar_columna(df_reg, ("Fibonacci",))

                if col_mon_r:
                    if col_fec_r:
                        df_reg["_dt_sort"] = pd.to_datetime(df_reg[col_fec_r], errors="coerce")
                        df_reg["_fec_norm"] = df_reg["_dt_sort"].dt.strftime("%Y-%m-%d").fillna(df_reg[col_fec_r].astype(str).str[:10])
                        df_reg = df_reg.sort_values("_dt_sort", kind="mergesort").reset_index(drop=True)
                    else:
                        df_reg["_fec_norm"] = ""
                    df_reg["base_clean"] = df_reg[col_mon_r].astype(str).str.strip().str.upper()

                    df_hoy = (
                        df_reg[df_reg["_fec_norm"] == fecha_hoy].copy()
                        if col_fec_r
                        else df_reg.iloc[0:0].copy()
                    )
                    if not df_hoy.empty and col_hor_r:
                        horas_val = df_hoy[col_hor_r].dropna().astype(str).str.strip()
                        horas_val = horas_val[horas_val != ""]
                        if not horas_val.empty:
                            ult_hora_hoy = horas_val.max()
                            df_hoy = df_hoy[df_hoy[col_hor_r].astype(str).str.strip() == ult_hora_hoy].copy()

                    if not df_hoy.empty and col_ent_r:
                        df_hoy = df_hoy[
                            ~df_hoy[col_ent_r].astype(str).str.upper().str.contains("DESCARTAD", na=False)
                        ].copy()

                    for base, grp in df_hoy.groupby("base_clean"):
                        sym, b_ok = _normalizar_sym_base(base)
                        if not sym:
                            continue
                        radar_live_syms.add(sym)
                        ult_f = grp.iloc[-1]
                        p_ult = _a_float_seguro(ult_f.get(col_pin_r) if col_pin_r else 0.0, 0.0)
                        prob_hist = _normalizar_pct_100(ult_f.get(col_eta_r) if col_eta_r else 65.0, 65.0)
                        cat_hist = (ult_f.get(col_cat_r) if col_cat_r else None) or "VERDE"
                        entrega_txt = str(ult_f.get(col_ent_r) or "").strip() if col_ent_r else ""
                        entrega_up = entrega_txt.upper()
                        et_norm_h = _normalizar_etapa_e1(cat_hist, prob_hist)
                        via_rap_h = bool(
                            (et_norm_h == "VERDE" and prob_hist >= UMBRAL_VIA_RAPIDA_VERDE_IA)
                            or "APROBADA_A_PRE_EXPLOSION" in entrega_up
                            or "VIA_RAPIDA_VERDE" in entrega_up
                        )
                        f_reg_h = str(grp.iloc[0].get("_fec_norm") or fecha_hoy)[:10]

                        _upsert_puente(
                            puente, sym, b_ok,
                            etapa_e1=cat_hist,
                            prob_ia_e1=prob_hist,
                            precio_e1=p_ult,
                            precio_actual_e1=p_ult,
                            estructura_1d_e1=(ult_f.get(col_e1d_r) if col_e1d_r else None) or "Suelo / Base 1d",
                            ventana_e1=(ult_f.get(col_ven_r) if col_ven_r else None) or "2-4 días",
                            dictamen_e1=(ult_f.get(col_mot_r) if col_mot_r else "") or "",
                            accion_e1=entrega_txt,
                            fib_e1=_a_float_seguro(ult_f.get(col_fib_r) if col_fib_r else 0.5, 0.5),
                            rep_e1=int(len(grp)),
                            fecha_e1=f_reg_h,
                            en_radar_activo_e1=True,
                            en_cazador=True,
                            graduada_90=bool(et_norm_h == "ROJO"),
                            prioridad_etapa2_hoy=via_rap_h,
                            fuente_live_cazador=excel_mas_fresco,
                            paso_por_verde_cazador=(sym in verdes_hist_caz or _etiqueta_color_simple(cat_hist) == "VERDE"),
                            via_rapida_verde=via_rap_h,
                        )

                    # 1) Rescate de TODAS las monedas aprobadas (APROBADA_A_PRE_EXPLOSION / VIA_RAPIDA_VERDE)
                    if col_ent_r:
                        df_aprob = df_reg[
                            df_reg[col_ent_r].astype(str).str.upper().str.contains(
                                "APROBADA_A_PRE_EXPLOSION|VIA_RAPIDA_VERDE", na=False
                            )
                        ].copy()
                        if "_dt_sort" in df_aprob.columns:
                            df_aprob = df_aprob.sort_values("_dt_sort", kind="mergesort")
                        for base, grp_ap in df_aprob.groupby("base_clean"):
                            sym, b_ok = _normalizar_sym_base(base)
                            if not sym:
                                continue
                            ult_ap = grp_ap.iloc[-1]
                            est_1d_ap = str(ult_ap.get(col_e1d_r) or "").strip() if col_e1d_r else "Suelo / Base 1d"
                            if "CAÍDA LIBRE" in est_1d_ap.upper():
                                continue
                            radar_live_syms.add(sym)
                            p_ap = _a_float_seguro(ult_ap.get(col_pin_r) if col_pin_r else 0.0, 0.0)
                            prob_ap = _normalizar_pct_100(ult_ap.get(col_eta_r) if col_eta_r else 95.0, 95.0)
                            f_ap = str(ult_ap.get("_fec_norm") or fecha_hoy)[:10]
                            ent_ap_txt = str(ult_ap.get(col_ent_r) or "APROBADA_A_PRE_EXPLOSION").strip()
                            _upsert_puente(
                                puente, sym, b_ok,
                                etapa_e1="VERDE",
                                prob_ia_e1=max(prob_ap, UMBRAL_VIA_RAPIDA_VERDE_IA),
                                precio_e1=p_ap,
                                precio_actual_e1=p_ap,
                                estructura_1d_e1=est_1d_ap or "Suelo / Base 1d",
                                ventana_e1=(ult_ap.get(col_ven_r) if col_ven_r else None) or "1-3 días",
                                dictamen_e1=(ult_ap.get(col_mot_r) if col_mot_r else "") or "APROBADA A PRE-EXPLOSIÓN (SEGUIMIENTO OBLIGATORIO)",
                                accion_e1=ent_ap_txt,
                                fib_e1=_a_float_seguro(ult_ap.get(col_fib_r) if col_fib_r else 0.5, 0.5),
                                rep_e1=int(len(grp_ap)),
                                fecha_e1=f_ap,
                                en_radar_activo_e1=True,
                                en_cazador=True,
                                graduada_90=False,
                                prioridad_etapa2_hoy=True,
                                fuente_live_cazador=excel_mas_fresco,
                                paso_por_verde_cazador=True,
                                via_rapida_verde=True,
                            )

                    # 2) Rescate reciente (7 días) para Rojas en embudo
                    if col_fec_r and "_dt_sort" in df_reg.columns:
                        dt_hoy_ref = pd.to_datetime(fecha_hoy, errors="coerce")
                        if pd.notna(dt_hoy_ref):
                            df_rec = df_reg[df_reg["_dt_sort"] >= (dt_hoy_ref - pd.Timedelta(days=7))].copy()
                            for base, grp in df_rec.groupby("base_clean"):
                                sym, b_ok = _normalizar_sym_base(base)
                                if not sym or sym in radar_live_syms:
                                    continue
                                ult_f = grp.iloc[-1]
                                cat_h = _etiqueta_color_simple(ult_f.get(col_cat_r) if col_cat_r else "")
                                prob_h = _normalizar_pct_100(ult_f.get(col_eta_r) if col_eta_r else 65.0, 65.0)
                                ent_txt = str(ult_f.get(col_ent_r) or "").upper() if col_ent_r else ""
                                est_1d_h = str(ult_f.get(col_e1d_r) or "").strip() if col_e1d_r else "Suelo / Base 1d"
                                fec_f = ult_f["_dt_sort"]
                                dias_ant = (dt_hoy_ref - fec_f).days if pd.notna(fec_f) else 99

                                es_roja_embudo = (
                                    cat_h == "ROJA"
                                    and dias_ant <= 7
                                    and "DESCARTAD" not in ent_txt
                                    and "CAÍDA LIBRE" not in est_1d_h.upper()
                                )
                                if not es_roja_embudo:
                                    continue

                                radar_live_syms.add(sym)
                                p_ult = _a_float_seguro(ult_f.get(col_pin_r) if col_pin_r else 0.0, 0.0)
                                f_orig = str(ult_f.get("_fec_norm") or fecha_hoy)[:10]
                                _upsert_puente(
                                    puente, sym, b_ok,
                                    etapa_e1="ROJO",
                                    prob_ia_e1=prob_h,
                                    precio_e1=p_ult,
                                    precio_actual_e1=0.0,
                                    estructura_1d_e1=est_1d_h or "Suelo / Base 1d",
                                    ventana_e1=(ult_f.get(col_ven_r) if col_ven_r else None) or "1-3 días",
                                    dictamen_e1=(ult_f.get(col_mot_r) if col_mot_r else "") or "ROJA EMBUDO CAZADOR",
                                    accion_e1="ROJA_EMBUDO_CAZADOR",
                                    fib_e1=_a_float_seguro(ult_f.get(col_fib_r) if col_fib_r else 0.5, 0.5),
                                    rep_e1=int(len(grp)),
                                    fecha_e1=f_orig,
                                    en_radar_activo_e1=True,
                                    en_cazador=True,
                                    graduada_90=True,
                                    prioridad_etapa2_hoy=False,
                                    fuente_live_cazador=excel_mas_fresco,
                                    paso_por_verde_cazador=(sym in verdes_hist_caz),
                                    via_rapida_verde=False,
                                    roja_embudo_cazador=True,
                                )
        except Exception as e:
            log.warning(f"No se pudo leer puente externo desde {ruta_caz}: {e}")

    log.info(
        f"Puente Espejo {VERSION_TAG} cargado: {len(puente)} monedas | "
        f"Activas hoy E1: {len(radar_live_syms)} | Aud Amarillas: {len(auditoria_amarillas)} | Aud Rojas: {len(auditoria_rojas)}."
    )
    return puente, cazador_unificado_rows, auditoria_amarillas, auditoria_rojas, memoria_radar_60d

def _evaluar_estado_amarillo_valido(sym: str, etapa_raw: str, p_caz: dict, r_reg: dict, aud_ama: dict) -> tuple:
    et = _normalizar_etapa_e1(etapa_raw, _normalizar_pct_100(p_caz.get("prob_ia_e1"), 65.0))
    if et not in ("AMARILLO", "INVESTIGACION_AMARILLA"):
        return et, ""

    paso_caz = bool(p_caz.get("paso_por_verde_cazador") or r_reg.get("paso_por_verde_cazador"))
    paso_pre = bool(
        r_reg.get("paso_por_verde_pre_explosion")
        or r_reg.get("fecha_verde")
        or _etiqueta_color_simple(r_reg.get("color_verde_previo")) == "VERDE"
    )
    info_aud = aud_ama.get(sym, {})
    aud_ok = bool(info_aud.get("Cumple_Regla_Nueva")) if info_aud else False

    if not EXIGIR_VERDE_PREVIO_AMARILLA:
        return "AMARILLO", "AMARILLA_HABILITADA"

    if paso_caz and (paso_pre or aud_ok):
        return "AMARILLO", "AMARILLA_VALIDA (Cazador + Pre-Exp VERDE)"

    faltantes = []
    if not paso_caz:
        faltantes.append("sin VERDE previo en Cazador Táctico")
    if not (paso_pre or aud_ok):
        faltantes.append("sin VERDE previo en Pre-Explosión")
    return "INVESTIGACION_AMARILLA", "INVESTIGACION_AMARILLA (" + ", ".join(faltantes) + ")"

# ==============================================================================
# 5. PASOS DEL PIPELINE EN CADENA (SINCRONIZADO EXCEL <-> TELEGRAM)
# ==============================================================================
def paso_1_hidratar_registro(ctx: dict) -> dict:
    dt_art = _extraer_dt_art(ctx)
    ctx["dt_art"] = dt_art
    fecha_hoy = dt_art.strftime("%Y-%m-%d")
    ts_now = dt_art.strftime("%Y-%m-%d %H:%M")
    log.info(f"[PASO 1/6] Hidratando universo Cazador Táctico ({fecha_hoy})...")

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

    reg_prev = data["registro_verdes"]
    puente_caz, cazador_unificado_rows, auditoria_amarillas, auditoria_rojas, memoria_radar_60d = cargar_puente_cazador_tactico(fecha_hoy, reg_prev)
    reg = data["registro_verdes"]
    ultimas_cazador_syms = set()
    amarillas_investigacion = []

    for sym, info_c in puente_caz.items():
        es_aprobada = _es_aprobada_obligatoria(info_c, reg.get(sym, {}))
        es_activo_hoy = bool(info_c.get("en_radar_activo_e1") or info_c.get("prioridad_etapa2_hoy") or es_aprobada)
        if es_activo_hoy:
            ultimas_cazador_syms.add(sym)
        base = info_c["ticker"]
        prob_ia_e1 = _normalizar_pct_100(info_c.get("prob_ia_e1"), 65.0)
        etapa_e1 = str(info_c.get("etapa_e1") or "VERDE").upper()
        rep_e1 = max(_a_int_seguro(info_c.get("rep_e1"), 1), _a_int_seguro(info_c.get("rep_hist_e1"), 1))
        wins_e1 = _a_int_seguro(info_c.get("wins_hist_e1"), 0)
        en_caz = bool(info_c.get("en_cazador", False))
        p_nuevo_ciclo = _a_float_seguro(info_c.get("precio_actual_e1"), 0.0) or _a_float_seguro(info_c.get("precio_e1"), 0.0)
        f_e1_caz = str(info_c.get("fecha_e1") or fecha_hoy)[:10]

        r_cur = reg.get(sym, {})
        if etapa_e1 == "VERDE" and sym in reg:
            r_cur["paso_por_verde_pre_explosion"] = True
            r_cur["color_verde_previo"] = "VERDE"
            if not r_cur.get("fecha_verde"):
                r_cur["fecha_verde"] = f_e1_caz or fecha_hoy

        etapa_ef, motivo_ama = _evaluar_estado_amarillo_valido(sym, etapa_e1, info_c, r_cur, auditoria_amarillas)
        if etapa_ef == "INVESTIGACION_AMARILLA":
            amarillas_investigacion.append({
                "symbol": sym,
                "ticker": base,
                "motivo": motivo_ama,
                "procedencia": auditoria_amarillas.get(sym, {}).get("Procedencia", "Sin VERDE previo en E1/E2"),
                "secuencia": auditoria_amarillas.get(sym, {}).get("Secuencia_Etapas", "AMARILLA"),
            })

        if sym not in reg:
            reg[sym] = {
                "symbol": sym,
                "ticker": base,
                "fecha_verde": f_e1_caz if etapa_e1 == "VERDE" else "",
                "ts_verde": ts_now if etapa_e1 == "VERDE" else "",
                "precio_verde": p_nuevo_ciclo if etapa_e1 == "VERDE" else 0.0,
                "precio_inicial_ref": p_nuevo_ciclo,
                "paso_por_verde_pre_explosion": (etapa_e1 == "VERDE"),
                "color_verde_previo": "VERDE" if etapa_e1 == "VERDE" else "",
                "en_radar_activo_e1": es_activo_hoy,
                "prioridad_etapa2_hoy": bool(info_c.get("prioridad_etapa2_hoy", False) or es_aprobada),
                "via_rapida_verde": bool(info_c.get("via_rapida_verde", False) or es_aprobada),
                "seguimiento_obligatorio_aprobada": es_aprobada,
                "roja_embudo_cazador": bool(info_c.get("roja_embudo_cazador", False)),
                "en_cazador": en_caz,
                "origen": "CAZADOR_TACTICO" if en_caz else "PRE_EXPLOSION",
                "estado": "INVESTIGACION_AMARILLA" if etapa_ef == "INVESTIGACION_AMARILLA" else "PENDIENTE",
                "motivo_amarilla": motivo_ama,
                "recurrencia_cazador": rep_e1,
                "ganadoras_hist": wins_e1,
                "color_actual": etapa_ef,
                "prob_ia_e1": prob_ia_e1,
                "ob_ratio_e1": _a_float_seguro(info_c.get("ob_ratio_e1"), 1.15),
                "fib_e1": _a_float_seguro(info_c.get("fib_e1"), 0.50),
                "ventana_tiempo_est": str(info_c.get("ventana_e1") or "2-4 días"),
                "estructura_actual": str(info_c.get("estructura_1d_e1") or "Suelo / Base 1d"),
                "dictamen_e1": str(info_c.get("dictamen_e1") or ""),
                "snapshots_entrada_roja": [],
            }
        else:
            est_prev = str(reg[sym].get("estado") or "").upper()
            f_prev = str(reg[sym].get("fecha_verde") or reg[sym].get("fecha_ultima_aprobacion") or "")[:10]
            if es_aprobada and (est_prev in ("DESCARTADA", "INVALIDADA", "BLOQUEADA") or (f_e1_caz and f_prev and f_e1_caz > f_prev)):
                if p_nuevo_ciclo > 0:
                    reg[sym]["precio_verde"] = p_nuevo_ciclo
                    reg[sym]["precio_inicial_ref"] = p_nuevo_ciclo
                reg[sym]["fecha_verde"] = f_e1_caz or fecha_hoy
                reg[sym]["ts_verde"] = ts_now
                reg[sym]["fecha_ultima_aprobacion"] = f_e1_caz or fecha_hoy
                reg[sym]["max_ganancia_pct"] = 0.0
                reg[sym]["retorno_max_pct"] = 0.0
                reg[sym]["snapshots_entrada_roja"] = []

            reg[sym]["en_radar_activo_e1"] = es_activo_hoy
            reg[sym]["prioridad_etapa2_hoy"] = bool(info_c.get("prioridad_etapa2_hoy", False) or es_aprobada)
            reg[sym]["via_rapida_verde"] = bool(info_c.get("via_rapida_verde", False) or es_aprobada)
            if es_aprobada:
                reg[sym]["seguimiento_obligatorio_aprobada"] = True
            reg[sym]["roja_embudo_cazador"] = bool(info_c.get("roja_embudo_cazador", False))
            if p_nuevo_ciclo > 0 and _a_float_seguro(reg[sym].get("precio_inicial_ref"), 0.0) <= 0:
                reg[sym]["precio_inicial_ref"] = p_nuevo_ciclo
            if en_caz:
                reg[sym]["en_cazador"] = True
                reg[sym]["origen"] = "CAZADOR_TACTICO"
            if etapa_e1 == "VERDE":
                reg[sym]["paso_por_verde_pre_explosion"] = True
                reg[sym]["color_verde_previo"] = "VERDE"
                if not reg[sym].get("fecha_verde"):
                    reg[sym]["fecha_verde"] = f_e1_caz or fecha_hoy
                if p_nuevo_ciclo > 0 and _a_float_seguro(reg[sym].get("precio_verde"), 0.0) <= 0:
                    reg[sym]["precio_verde"] = p_nuevo_ciclo
            if etapa_ef == "INVESTIGACION_AMARILLA":
                reg[sym]["estado"] = "INVESTIGACION_AMARILLA"
                reg[sym]["motivo_amarilla"] = motivo_ama
            elif str(reg[sym].get("estado") or "").upper() in ("DESCARTADA", "INVALIDADA", "BLOQUEADA", "INVESTIGACION_AMARILLA"):
                reg[sym]["estado"] = "PENDIENTE"
                reg[sym]["motivo_amarilla"] = motivo_ama
            reg[sym]["color_actual"] = etapa_ef
            reg[sym]["prob_ia_e1"] = prob_ia_e1
            reg[sym]["recurrencia_cazador"] = max(_a_int_seguro(reg[sym].get("recurrencia_cazador"), 1), rep_e1)
            reg[sym].setdefault("snapshots_entrada_roja", [])

    ctx["puente_cazador"] = puente_caz
    ctx["cazador_unificado_rows"] = cazador_unificado_rows
    ctx["auditoria_amarillas"] = auditoria_amarillas
    ctx["auditoria_rojas"] = auditoria_rojas
    ctx["memoria_radar_60d"] = memoria_radar_60d
    ctx["amarillas_investigacion"] = amarillas_investigacion
    ctx["ultimas_cazador_syms"] = ultimas_cazador_syms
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

    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    puente = ctx.get("puente_cazador") or {}
    ult_syms = set(ctx.get("ultimas_cazador_syms") or [])
    for sym, m_item in mapa_mkt.items():
        p_live = float(m_item.get("precio_f") or 0.0)
        if p_live <= 0:
            continue
        p_caz = puente.get(sym)
        if isinstance(p_caz, dict):
            if _a_float_seguro(p_caz.get("precio_e1"), 0.0) <= 0:
                p_caz["precio_e1"] = p_live
            if _a_float_seguro(p_caz.get("precio_actual_e1"), 0.0) <= 0:
                p_caz["precio_actual_e1"] = p_live
        r_item = reg.get(sym)
        if isinstance(r_item, dict) and (sym in ult_syms or bool(p_caz) or str(r_item.get("estado") or "").upper() == "PENDIENTE"):
            if _a_float_seguro(r_item.get("precio_inicial_ref"), 0.0) <= 0:
                r_item["precio_inicial_ref"] = p_live
            if _a_float_seguro(r_item.get("precio_verde"), 0.0) <= 0:
                r_item["precio_verde"] = p_live

    ctx["mapa_mkt"] = mapa_mkt
    ctx["web_spot"] = web_spot
    ctx["mercado_ok"] = bool(mapa_mkt)
    return ctx

def _calcular_ganadoras_dia_unificadas(ctx: dict, ganadoras_hist: list) -> list:
    fecha_hoy = str(ctx.get("fecha_hoy") or ahora_art().strftime("%Y-%m-%d"))
    dt_art = _extraer_dt_art(ctx)
    session = ctx.get("session")
    mapa_mkt = ctx.get("mapa_mkt") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    puente = ctx.get("puente_cazador") or {}
    aud_roj = ctx.get("auditoria_rojas") or {}
    aud_ama = ctx.get("auditoria_amarillas") or {}

    unificadas = {}

    for g in (ganadoras_hist or []):
        f_g = str(g.get("Fecha Ganadora") or g.get("Fecha Verde") or "")[:10]
        max_g = _a_float_seguro(g.get("Max Subida %"), 0.0)
        if f_g == fecha_hoy and max_g >= UMBRAL_GANADORA_PCT:
            sym, base = _normalizar_sym_base(g.get("Moneda"))
            if not sym:
                continue
            p_ent = _a_float_seguro(g.get("Precio Entrada"), 0.0)
            p_act = _a_float_seguro(g.get("Precio Actual"), 0.0) or float(mapa_mkt.get(sym, {}).get("precio_f", 0.0))
            if p_ent <= 0 and p_act > 0 and max_g > -99.0:
                p_ent = round(p_act / (1.0 + max_g / 100.0), 8)
            estado_radar = (
                "CAPTURADA_EN_TOP" if (sym in puente or sym in aud_roj or sym in aud_ama)
                else ("APROBADA_EN_SEGUIMIENTO" if (reg.get(sym) or {}).get("seguimiento_obligatorio_aprobada") else "FUERA_DE_RADAR")
            )
            unificadas[base] = {
                "Fecha": fecha_hoy,
                "Moneda": base,
                "Precio_Inicio_00h": p_ent,
                "Precio_Actual": p_act,
                "Max_Subida_Hoy_Pct": round(max_g, 2),
                "Var_00h_Pct": round(max_g, 2),
                "Estado_Radar": estado_radar,
                "En_Pre_Explosion": g.get("En_Pre_Explosion", "NO"),
                "Fuente": g.get("Fuente", "AUDITORIA_GANADORAS"),
            }

    candidatos_dia = [
        m for m in mapa_mkt.values()
        if float(m.get("pct_24h", 0.0)) >= (UMBRAL_GANADORA_PCT - 3.0)
    ]
    candidatos_dia.sort(key=lambda x: float(x.get("pct_24h", 0.0)), reverse=True)

    intra_map = {}
    if session and candidatos_dia:
        with ThreadPoolExecutor(max_workers=MAX_WORKERS_BINANCE) as ex:
            futs = {
                ex.submit(_obtener_var_desde_00h_art, session, m["symbol"], float(m["precio_f"]), dt_art): m
                for m in candidatos_dia[:35]
            }
            for fut in as_completed(futs):
                m_obj = futs[fut]
                try:
                    intra_map[m_obj["symbol"]] = fut.result()
                except Exception:
                    intra_map[m_obj["symbol"]] = {"ok": False}

    for m in candidatos_dia[:35]:
        sym = m["symbol"]
        base = m["base"]
        p_act = float(m["precio_f"])
        inf = intra_map.get(sym) or {}
        if inf.get("ok"):
            sub_00h = _a_float_seguro(inf.get("max_00h_pct"), 0.0)
            var_00h = _a_float_seguro(inf.get("var_00h_pct"), 0.0)
            p_ini_00h = _a_float_seguro(inf.get("precio_00h_art"), p_act)
        else:
            sub_00h = _a_float_seguro(m.get("pct_24h"), 0.0)
            var_00h = sub_00h
            p_ini_00h = _a_float_seguro(m.get("low_f"), p_act)

        if sub_00h < UMBRAL_GANADORA_PCT:
            continue

        r_pre = reg.get(sym) or {}
        if sym in puente or sym in aud_roj or sym in aud_ama:
            estado_radar = "CAPTURADA_EN_TOP"
        elif r_pre.get("seguimiento_obligatorio_aprobada") or r_pre.get("via_rapida_verde"):
            estado_radar = "APROBADA_EN_SEGUIMIENTO"
        else:
            estado_radar = "FUERA_DE_RADAR"

        prev = unificadas.get(base)
        mejor_sub = max(sub_00h, _a_float_seguro(prev.get("Max_Subida_Hoy_Pct"), 0.0)) if prev else sub_00h
        unificadas[base] = {
            "Fecha": fecha_hoy,
            "Moneda": base,
            "Precio_Inicio_00h": p_ini_00h if p_ini_00h > 0 else (prev.get("Precio_Inicio_00h", 0.0) if prev else 0.0),
            "Precio_Actual": p_act,
            "Max_Subida_Hoy_Pct": round(mejor_sub, 2),
            "Var_00h_Pct": round(var_00h, 2),
            "Estado_Radar": estado_radar,
            "En_Pre_Explosion": "SÍ" if (r_pre or sym in puente) else "NO",
            "Fuente": "BINANCE_00H_ART",
        }

    lista_final = sorted(unificadas.values(), key=lambda x: x["Max_Subida_Hoy_Pct"], reverse=True)
    ctx["ganadoras_dia_unificadas"] = lista_final
    return lista_final

# ==============================================================================
# 6. EVALUACIÓN TÉCNICA, SINCRONIZACIÓN TOTAL DE EXCEL Y REPORTE TELEGRAM
# ==============================================================================
def _evaluar_candidatos_tecnicos(ctx: dict) -> list:
    session = ctx.get("session")
    mapa_mkt = ctx.get("mapa_mkt") or {}
    web_spot = ctx.get("web_spot") or []
    puente = ctx.get("puente_cazador") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    radar_activos = set(ctx.get("ultimas_cazador_syms") or [])
    aud_ama = ctx.get("auditoria_amarillas") or {}
    aud_roj = ctx.get("auditoria_rojas") or {}
    ts_now = str(ctx.get("ts_now") or ahora_art().strftime("%Y-%m-%d %H:%M"))

    prioritarios = []
    for s, p_info in puente.items():
        if s not in mapa_mkt:
            continue
        es_aprob = _es_aprobada_obligatoria(p_info, reg.get(s, {}))
        if es_aprob or p_info.get("prioridad_etapa2_hoy") or p_info.get("fuente_live_cazador") or s in radar_activos:
            if s not in prioritarios:
                prioritarios.append(s)

    secundarios_raw = []
    for s, p_info in puente.items():
        if s not in mapa_mkt or s in prioritarios:
            continue
        if p_info.get("en_cazador"):
            secundarios_raw.append((s, p_info.get("rep_e1", 1), p_info.get("prob_ia_e1", 50.0)))
    secundarios_raw.sort(key=lambda x: (x[1], x[2]), reverse=True)
    secundarios = [x[0] for x in secundarios_raw]

    centinela_pool = [
        m for m in web_spot
        if m["symbol"] not in prioritarios
        and m["symbol"] not in secundarios
        and -4.5 <= float(m.get("pct_24h", 0.0)) <= 11.5
        and float(m.get("vol_spot", 0.0)) >= 250_000
        and float(m.get("vol_total", 0.0)) >= 400_000
        and float(m.get("pos_rango_24h", 0.5)) <= 0.72
    ]
    centinela_pool.sort(key=lambda x: float(x.get("vol_spot", 0.0)), reverse=True)
    centinela_syms = {m["symbol"] for m in centinela_pool[:12]}

    top_e1_limit = max(25, len(prioritarios) + 5)
    candidatos_syms = (prioritarios + secundarios)[:top_e1_limit] + [m["symbol"] for m in centinela_pool[:12]]
    resultados = []

    if not session or not candidatos_syms:
        return resultados

    def _worker(sym: str):
        mkt = mapa_mkt[sym]
        tec = analizar_tecnico_pre_explosion(session, sym)
        es_centinela = sym in centinela_syms
        p_caz = puente.get(sym, {})
        r_reg = reg.get(sym, {})
        es_aprobada = _es_aprobada_obligatoria(p_caz, r_reg)

        etapa_raw = p_caz.get("etapa_e1") or r_reg.get("color_actual") or ("ROJO" if es_centinela else "VERDE")
        etapa_ef, motivo_ama = _evaluar_estado_amarillo_valido(sym, etapa_raw, p_caz, r_reg, aud_ama)

        prob_e1 = _normalizar_pct_100(
            p_caz.get("prob_ia_e1") if p_caz.get("prob_ia_e1") is not None else r_reg.get("prob_ia_e1"),
            85.0 if es_centinela else 65.0,
        )
        rep_e1 = max(1, _a_int_seguro(p_caz.get("rep_e1") or r_reg.get("recurrencia_cazador"), 1))
        ob_vivo = _a_float_seguro(tec.get("ob_ratio_live"), _a_float_seguro(p_caz.get("ob_ratio_e1"), 1.15))
        vol_1h = _a_float_seguro(tec.get("vol_surge"), 1.0)
        vol_15m = _a_float_seguro(tec.get("vol_ratio_15m"), 1.0)
        rsi_1h = _a_float_seguro(tec.get("rsi_1h"), 50.0)
        atr_1h_pct = _a_float_seguro(tec.get("atr_1h_pct"), 2.2)
        spread_15m = _a_float_seguro(tec.get("spread_ma_pct"), 9.99)
        gatillo_15m = bool(tec.get("gatillo_15m"))
        pct_24h = float(mkt["pct_24h"])

        c_ob = ob_vivo >= 1.43
        c_v1h = vol_1h >= 1.25
        c_rsi = 33.0 <= rsi_1h <= 68.0
        c_spr = spread_15m <= 2.20
        c_rep = rep_e1 >= 3
        c_v15 = vol_15m >= 1.35
        checks_ok = int(c_ob) + int(c_v1h) + int(c_rsi) + int(c_spr) + int(c_rep) + int(c_v15)

        if es_centinela:
            if not (checks_ok >= 4 and (gatillo_15m or vol_15m >= 2.20 or ob_vivo >= 1.50)):
                return None

        precio = float(mkt["precio_f"])
        if isinstance(r_reg, dict) and precio > 0:
            if _a_float_seguro(r_reg.get("precio_inicial_ref"), 0.0) <= 0:
                r_reg["precio_inicial_ref"] = precio
            if etapa_ef == "VERDE" and _a_float_seguro(r_reg.get("precio_verde"), 0.0) <= 0:
                r_reg["precio_verde"] = precio

        p_ref_e1 = (
            _a_float_seguro(r_reg.get("precio_verde"), 0.0)
            or _a_float_seguro(r_reg.get("precio_inicial_ref"), 0.0)
            or _a_float_seguro(p_caz.get("precio_e1"), 0.0)
            or precio
        )
        ret_ref_pct = round(((precio - p_ref_e1) / p_ref_e1) * 100.0, 2) if p_ref_e1 > 0 else 0.0

        if etapa_ef == "ROJO" and isinstance(r_reg, dict):
            patron_roj = aud_roj.get(sym, {}).get("Patron_Evolucion", "ROJA_DIRECTA")
            _registrar_snapshot_entrada_roja(r_reg, ts_now, precio, tec, patron_roj, checks_ok)

        via_rapida_verde = bool(p_caz.get("via_rapida_verde") or r_reg.get("via_rapida_verde") or es_aprobada)
        roja_embudo_caz = bool(p_caz.get("roja_embudo_cazador") or r_reg.get("roja_embudo_cazador"))
        modo_descuento = bool(
            etapa_ef == "ROJO"
            and (-4.8 <= pct_24h <= -1.2)
            and ob_vivo >= 1.43
            and spread_15m <= 2.50
        )
        modo_rebote = bool(r_reg.get("modo_rebote_2do_impulso") and rsi_1h <= 65.0)

        sl_atr_pct = -max(abs(STOP_LOSS_PRECISION_PCT), min(abs(STOP_LOSS_MAX_ATR_PCT), round((atr_1h_pct * 1.6) / 100.0, 4)))
        sl_prec = precio * (1.0 + sl_atr_pct)
        limit_tramo2 = precio * 0.975
        tp1_prec = precio * (1.0 + TP1_MEDIANA_ROJAS_PCT)
        tp2_prec = precio * (1.0 + TP2_MEDIA_ROJAS_PCT)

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

        if faltantes:
            faltantes_txt = " + ".join(faltantes[:2])
            if modo_descuento:
                faltantes_txt = f"DESCUENTO {pct_24h:+.1f}% (Limit2 {formatear_precio(limit_tramo2)}) • {faltantes_txt}"
            elif modo_rebote:
                faltantes_txt = f"2DO IMPULSO • {faltantes_txt}"
        else:
            faltantes_txt = "🟢 6/6 DISPARO LISTO (Sin faltantes)"
            if modo_descuento:
                faltantes_txt = f"🟢 6/6 LISTO • DESCUENTO {pct_24h:+.1f}% (Limit2 {formatear_precio(limit_tramo2)})"
            elif modo_rebote:
                faltantes_txt = "🟢 6/6 LISTO • 2DO IMPULSO"

        es_radar_e1 = sym in radar_activos or bool(p_caz.get("en_radar_activo_e1")) or bool(p_caz.get("prioridad_etapa2_hoy")) or es_aprobada or es_centinela
        extendida_24h = pct_24h > MAX_VAR_24H_ANTES_EXPLOSION
        caida_fuerte_24h = pct_24h < MIN_VAR_24H_OPERABLE
        sobrecomprada = rsi_1h > 68.0

        bonus_sync = (
            20.0 if (es_aprobada or p_caz.get("prioridad_etapa2_hoy") or via_rapida_verde)
            else (14.0 if (es_radar_e1 or roja_embudo_caz) else (4.0 if p_caz.get("en_cazador") else 0.0))
        )
        if modo_descuento:
            bonus_sync += 4.0
        if modo_rebote:
            bonus_sync += 3.0

        penalizacion = 0.0
        if extendida_24h and not es_aprobada:
            penalizacion += 22.0
        if caida_fuerte_24h and not es_aprobada:
            penalizacion += 18.0
        if sobrecomprada:
            penalizacion += 10.0
        if etapa_ef == "INVESTIGACION_AMARILLA":
            penalizacion += 25.0

        score_comb = round(
            max(
                5.0,
                min(
                    99.9,
                    0.50 * tec.get("score_tecnico", 50)
                    + 0.35 * prob_e1
                    + 0.15 * (checks_ok / 6.0 * 100.0)
                    + bonus_sync
                    - penalizacion,
                ),
            ),
            1,
        )
        precision_pct = int(
            round((0.45 * (checks_ok / 6.0) + 0.35 * min(1.0, prob_e1 / 100.0) + 0.20 * (1.0 if es_radar_e1 else 0.6)) * 100)
        )

        apta_val = "INVESTIGACION" if etapa_ef == "INVESTIGACION_AMARILLA" else ("SÍ" if (checks_ok >= 3 or es_aprobada) else "PARCIAL")

        return {
            "symbol": sym,
            "base": mkt["base"],
            "precio": precio,
            "pct_24h": pct_24h,
            "ret_ref_pct": ret_ref_pct,
            "vol_24h_m": round(mkt.get("vol_spot", 0.0) / 1_000_000.0, 2),
            "etapa": etapa_ef,
            "apta": apta_val,
            "motivo_amarilla": motivo_ama,
            "prob_e1": prob_e1,
            "rep_e1": rep_e1,
            "es_radar_e1": es_radar_e1,
            "es_live_radar": bool(p_caz.get("fuente_live_cazador") or p_caz.get("prioridad_etapa2_hoy") or es_aprobada or es_centinela),
            "en_cazador": bool(p_caz.get("en_cazador") or sym in reg),
            "via_rapida_verde": via_rapida_verde,
            "seguimiento_obligatorio": es_aprobada,
            "roja_embudo_cazador": roja_embudo_caz,
            "centinela_spot": es_centinela,
            "modo_descuento": modo_descuento,
            "modo_rebote": modo_rebote,
            "extendida_24h": extendida_24h,
            "caida_fuerte_24h": caida_fuerte_24h,
            "score_comb": score_comb,
            "precision_pct": precision_pct,
            "checks_ok": checks_ok,
            "faltantes_txt": faltantes_txt,
            "gatillo_15m": gatillo_15m,
            "rsi_1h": rsi_1h,
            "atr_1h_pct": atr_1h_pct,
            "sl_dinamico_pct": round(sl_atr_pct * 100.0, 2),
            "vol_surge": vol_1h,
            "vol_ratio_15m": vol_15m,
            "ob_ratio": ob_vivo,
            "spread_ma_pct": spread_15m,
            "estructura_1d": tec.get("estructura_1d", "Suelo / Base 1d"),
            "ventana_e1": str(p_caz.get("ventana_e1") or "2-4 días"),
            "motivo_15m": tec.get("motivo_15m", ""),
            "sl_prec": sl_prec,
            "limit_tramo2": limit_tramo2,
            "tp1_prec": tp1_prec,
            "tp2_prec": tp2_prec,
        }

    with ThreadPoolExecutor(max_workers=MAX_WORKERS_BINANCE) as ex:
        futuros = {ex.submit(_worker, s): s for s in candidatos_syms}
        for fut in as_completed(futuros):
            try:
                res_w = fut.result()
                if res_w is not None:
                    resultados.append(res_w)
            except Exception as e:
                log.debug(f"Error evaluando {futuros[fut]}: {e}")

    resultados.sort(
        key=lambda x: (
            x["etapa"] != "INVESTIGACION_AMARILLA",
            bool(x.get("seguimiento_obligatorio")),
            not (x["extendida_24h"] or x["caida_fuerte_24h"]),
            x["es_live_radar"],
            x["es_radar_e1"],
            x["gatillo_15m"],
            x["score_comb"],
        ),
        reverse=True,
    )
    return resultados

def _limpiar_y_deduplicar_hoja_candidatas(
    ws2,
    candidatos: list,
    aud_ama: dict,
    reg: dict,
    puente: dict,
    activos: set = None,
) -> list:
    if ws2 is None:
        return []

    cand_live = {c["base"].upper(): c for c in (candidatos or [])}
    rows_raw = []
    for r in range(2, ws2.max_row + 1):
        vals = [ws2.cell(r, c).value for c in range(1, 16)]
        if vals[0]:
            rows_raw.append(vals)

    prio_bloque = {"ROJO": 3, "AMARILLO": 2, "VERDE": 1, "INVESTIGACION_AMARILLA": 0}
    dedup = {}

    for c in (candidatos or []):
        mon_val = c["base"].upper()
        dedup[mon_val] = [
            c["base"],
            c["etapa"],
            c.get("apta", "INVESTIGACION" if c["etapa"] == "INVESTIGACION_AMARILLA" else ("SÍ" if c["checks_ok"] >= 3 else "PARCIAL")),
            c["score_comb"],
            c["precio"],
            c["pct_24h"],
            c.get("ret_ref_pct", 0.0),
            c["vol_24h_m"],
            "SÍ" if c["gatillo_15m"] else "NO",
            c["rsi_1h"],
            c["ob_ratio"],
            c["estructura_1d"],
            round(c["sl_prec"], 8),
            round(c["tp1_prec"], 8),
            round(c["tp2_prec"], 8),
        ]

    for row in rows_raw:
        mon_val = str(row[0] or "").strip().upper()
        if not mon_val or mon_val in cand_live:
            continue
        sym, _ = _normalizar_sym_base(mon_val)
        if not sym or (activos and sym not in activos):
            continue
        bloque_val = str(row[1] or "").strip().upper()

        if "AMARILL" in bloque_val:
            info_aud = aud_ama.get(sym, {})
            r_reg = reg.get(sym, {})
            p_caz = puente.get(sym, {})
            cumple = bool(
                info_aud.get("Cumple_Regla_Nueva")
                or (
                    (p_caz.get("paso_por_verde_cazador") or r_reg.get("paso_por_verde_cazador"))
                    and (r_reg.get("paso_por_verde_pre_explosion") or r_reg.get("fecha_verde"))
                )
            )
            if not cumple:
                row[1] = "INVESTIGACION_AMARILLA"
                row[2] = "INVESTIGACION"

        bloque_norm = str(row[1] or "").strip().upper()
        score_val = _a_float_seguro(row[3], 0.0)

        if mon_val not in dedup:
            dedup[mon_val] = row
        else:
            prev_bloque = str(dedup[mon_val][1] or "").strip().upper()
            prev_score = _a_float_seguro(dedup[mon_val][3], 0.0)
            if bloque_norm == "INVESTIGACION_AMARILLA" and prev_bloque == "ROJO" and score_val < 50.0:
                dedup[mon_val] = row
            elif (prio_bloque.get(bloque_norm, 0), score_val) > (prio_bloque.get(prev_bloque, 0), prev_score):
                dedup[mon_val] = row

    clean_rows = sorted(
        dedup.values(),
        key=lambda x: (prio_bloque.get(str(x[1] or "").strip().upper(), 0), _a_float_seguro(x[3], 0.0)),
        reverse=True,
    )
    for r in range(2, ws2.max_row + 1):
        for c in range(1, 16):
            ws2.cell(r, c).value = None

    for idx, rvals in enumerate(clean_rows, start=2):
        for c, val in enumerate(rvals, start=1):
            ws2.cell(idx, c).value = _valor_celda_seguro(val)

    return clean_rows

def _actualizar_hoja_ganadoras_hoy(
    wb: openpyxl.Workbook,
    ganadoras_hist: list,
    candidatos: list,
    reg: dict,
    ts_now: str,
    fecha_hoy: str,
    ganadoras_dia_unif: list = None,
) -> dict:
    if HOJA_GANADORAS_HIST in wb.sheetnames:
        del wb[HOJA_GANADORAS_HIST]
    ws = wb.create_sheet(title=HOJA_GANADORAS_HIST, index=3 if len(wb.sheetnames) >= 3 else len(wb.sheetnames))

    headers = [
        "Moneda", "Precio Entrada", "Precio Actual", "Retorno %",
        "Max Subida %", "Win_8Pct", "Win_15_5Pct", "Fecha Verde",
        "Fecha Ganadora", "En_Pre_Explosion", "Color_Pre_Explosion",
        "Demora_Dias", "Fuente", "Pico Hist / Mes %"
    ]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=1, column=col_idx, value=h)

    ganadoras_consolidadas = []
    vistos_hoy_3 = set()
    for item in (ganadoras_hist or []):
        row_it = dict(item)
        m_it = str(row_it.get("Moneda") or "").strip().upper()
        max_s = _a_float_seguro(row_it.get("Max Subida %"), 0.0)
        p_ent = _a_float_seguro(row_it.get("Precio Entrada"), 0.0)
        p_act = _a_float_seguro(row_it.get("Precio Actual"), 0.0)
        ret_v = _a_float_seguro(row_it.get("Retorno %"), 0.0)
        f_ver = str(row_it.get("Fecha Verde") or "").strip()
        f_gan = str(row_it.get("Fecha Ganadora") or "").strip()

        if p_ent > 0 and p_act > 0 and ret_v == 0.0:
            row_it["Retorno %"] = round(((p_act - p_ent) / p_ent) * 100.0, 2)
        if p_act <= 0.0:
            f_src = str(row_it.get("Fuente") or "").strip()
            if f_src and "SIN_COTIZACION_VIVA" not in f_src:
                row_it["Fuente"] = f"{f_src} | SIN_COTIZACION_VIVA"
        if (not f_gan or f_gan.lower().startswith("esperando")) and max_s >= UMBRAL_GANADORA_PCT:
            f_gan = f_ver if f_ver else fecha_hoy
            row_it["Fecha Ganadora"] = f_gan
        if f_gan[:10] == fecha_hoy and m_it:
            vistos_hoy_3.add(m_it)
        ganadoras_consolidadas.append(row_it)

    for g_hoy in (ganadoras_dia_unif or []):
        m_h = str(g_hoy.get("Moneda") or "").strip().upper()
        max_h = _a_float_seguro(g_hoy.get("Max_Subida_Hoy_Pct"), 0.0)
        if not m_h or max_h < UMBRAL_GANADORA_PCT or m_h in vistos_hoy_3:
            continue
        vistos_hoy_3.add(m_h)
        p_ini_h = _a_float_seguro(g_hoy.get("Precio_Inicio_00h"), 0.0)
        p_act_h = _a_float_seguro(g_hoy.get("Precio_Actual"), 0.0)
        ret_h = round(((p_act_h - p_ini_h) / p_ini_h) * 100.0, 2) if (p_ini_h > 0 and p_act_h > 0) else _a_float_seguro(g_hoy.get("Var_00h_Pct"), 0.0)
        en_pre_h = str(g_hoy.get("En_Pre_Explosion") or "NO").strip()
        ganadoras_consolidadas.append({
            "Moneda": m_h,
            "Precio Entrada": p_ini_h,
            "Precio Actual": p_act_h,
            "Retorno %": ret_h,
            "Max Subida %": max_h,
            "Win_8Pct": "SI" if max_h >= UMBRAL_GANADORA_PCT else "NO",
            "Win_15_5Pct": "SI" if max_h >= UMBRAL_EXPLOSION_TP1_PCT else "NO",
            "Fecha Verde": fecha_hoy,
            "Fecha Ganadora": fecha_hoy,
            "En_Pre_Explosion": en_pre_h,
            "Color_Pre_Explosion": "ROJO" if en_pre_h == "SÍ" else "",
            "Demora_Dias": 0,
            "Fuente": str(g_hoy.get("Fuente") or "BINANCE_00H_ART"),
            "Pico Hist / Mes %": max_h,
        })

    for r_idx, item in enumerate(ganadoras_consolidadas, start=2):
        for c_idx, h in enumerate(headers, start=1):
            ws.cell(row=r_idx, column=c_idx, value=_valor_celda_seguro(item.get(h, "")))

    tot_gan = len(ganadoras_consolidadas)
    fechas_unicas = {
        str(x.get("Fecha Ganadora") or x.get("Fecha Verde") or "")[:10]
        for x in ganadoras_consolidadas
        if str(x.get("Fecha Ganadora") or x.get("Fecha Verde") or "").strip()
        and not str(x.get("Fecha Ganadora") or "").strip().lower().startswith("esperando")
    }
    dias_auditados = max(1, len(fechas_unicas))
    prom_gan_dia = round(tot_gan / dias_auditados, 1) if tot_gan > 0 else 0.0
    gan_hoy = max(len(ganadoras_dia_unif or []), len(vistos_hoy_3))
    en_pre_cnt = sum(1 for x in ganadoras_consolidadas if x.get("En_Pre_Explosion") == "SÍ")
    cobertura_pre_pct = round((en_pre_cnt / tot_gan) * 100.0, 1) if tot_gan > 0 else 0.0

    rojas_compresion = [
        c for c in (candidatos or [])
        if c.get("etapa") == "ROJO" and not c.get("extendida_24h")
    ]
    tot_pre_auditadas = max(1, len(reg or {}))
    gan_unicas_pre = len({
        x["Moneda"] for x in ganadoras_consolidadas if x.get("En_Pre_Explosion") == "SÍ"
    })
    efectividad_pre_pct = round((gan_unicas_pre / tot_pre_auditadas) * 100.0, 1) if tot_pre_auditadas > 0 else 0.0

    ws["O1"] = f"COMPARATIVA GANADORAS VS PRE-EXPLOSIÓN ({ts_now} ART)"
    ws["P1"] = "VALOR"
    ws["Q1"] = "DETALLE / INTEGRIDAD"

    aviso_vacio = "⚠️ Sin registros en 3_GANADORAS_HOY en este corte." if tot_gan == 0 else f"En {dias_auditados} días auditados"
    comp_rows = [
        ("1. Total registros históricos en Ganadoras", tot_gan, aviso_vacio),
        ("2. Promedio monedas ganadoras por día", prom_gan_dia, f"Ganadoras hoy ({fecha_hoy} desde 00h ART): {gan_hoy}"),
        ("3. Monedas en ROJO listas / en compresión hoy", len(rojas_compresion), ", ".join(c["base"] for c in rojas_compresion[:8]) or "Ninguna activa"),
        ("4. Ganadoras que pasaron por Pre-Explosión", en_pre_cnt, f"Cobertura: {cobertura_pre_pct}% ({tot_gan - en_pre_cnt} sin alerta previa)"),
        ("5. Efectividad real universo Pre-Explosión", f"{efectividad_pre_pct}%", f"{gan_unicas_pre} ganadoras de {tot_pre_auditadas} auditadas en Pre-Explosión"),
    ]
    for idx_c, (lbl, val, det) in enumerate(comp_rows, start=2):
        ws.cell(row=idx_c, column=15, value=lbl)
        ws.cell(row=idx_c, column=16, value=_valor_celda_seguro(val))
        ws.cell(row=idx_c, column=17, value=det)

    return {
        "tot_gan": tot_gan,
        "prom_gan_dia": prom_gan_dia,
        "gan_hoy": gan_hoy,
        "rojas_compresion": len(rojas_compresion),
        "cobertura_pre_pct": cobertura_pre_pct,
        "efectividad_pre_pct": efectividad_pre_pct,
        "vacia_en_corte": tot_gan == 0,
    }

def _actualizar_hoja_12_autopsia_ganadoras(wb: openpyxl.Workbook, ganadoras_dia_unif: list, ganadoras_hist: list, ts_now: str) -> None:
    if HOJA_AUTOPSIA_GANADORAS in wb.sheetnames:
        del wb[HOJA_AUTOPSIA_GANADORAS]
    ws12 = wb.create_sheet(title=HOJA_AUTOPSIA_GANADORAS)
    ws12["A1"] = f"12_AUTOPSIA_GANADORAS — GANADORAS DEL DÍA (DESDE 00:00 ART) Y TOP HISTÓRICO ({ts_now} ART)"
    ws12["A2"] = "Actualizada en vivo en cada corrida: primero las explosiones del día desde 00:00 ART (>= +8%), luego el histórico."

    headers = [
        "Fecha", "Moneda", "Estado_Radar", "Precio_Inicio_00h", "Precio_Actual",
        "Var_00h_Pct", "Max_Subida_Hoy_Pct", "En_Pre_Explosion", "Fuente"
    ]
    for c_i, h in enumerate(headers, start=1):
        ws12.cell(4, c_i, h)

    filas12 = []
    vistos12 = set()
    for g in (ganadoras_dia_unif or []):
        m = str(g.get("Moneda") or "").upper()
        f = str(g.get("Fecha") or "")[:10]
        if (m, f) in vistos12:
            continue
        vistos12.add((m, f))
        filas12.append([
            f, m, g.get("Estado_Radar", "FUERA_DE_RADAR"),
            g.get("Precio_Inicio_00h", 0.0), g.get("Precio_Actual", 0.0),
            g.get("Var_00h_Pct", 0.0), g.get("Max_Subida_Hoy_Pct", 0.0),
            g.get("En_Pre_Explosion", "NO"), g.get("Fuente", "BINANCE_00H_ART"),
        ])

    for gh in (ganadoras_hist or [])[:80]:
        m = str(gh.get("Moneda") or "").upper()
        f = str(gh.get("Fecha Ganadora") or gh.get("Fecha Verde") or "")[:10]
        if (m, f) in vistos12:
            continue
        vistos12.add((m, f))
        max_h = _a_float_seguro(gh.get("Max Subida %"), 0.0)
        filas12.append([
            f, m, "HISTORICA_REGISTRADA",
            gh.get("Precio Entrada", 0.0), gh.get("Precio Actual", 0.0),
            _a_float_seguro(gh.get("Retorno %"), max_h), max_h,
            gh.get("En_Pre_Explosion", "NO"), gh.get("Fuente", "HISTORICO"),
        ])

    for idx_r, rvals in enumerate(filas12, start=5):
        for c_i, v in enumerate(rvals, start=1):
            ws12.cell(idx_r, c_i, _valor_celda_seguro(v))

def _sincronizar_hoja_precision_rojas(wb: openpyxl.Workbook, candidatos: list, puente: dict) -> None:
    if "13_PRECISION_TRADER_ROJAS" not in wb.sheetnames:
        return
    ws13 = wb["13_PRECISION_TRADER_ROJAS"]
    rojas_live = [c for c in (candidatos or []) if c.get("etapa") == "ROJO" and (c.get("es_live_radar") or c.get("es_radar_e1"))]
    if not rojas_live:
        return

    old_max_row = ws13.max_row
    bases_live = {c["base"].upper() for c in rojas_live}
    existing = []
    for r in range(7, old_max_row + 1):
        m = str(ws13.cell(r, 2).value or "").strip().upper()
        if not m or m in bases_live:
            continue
        existing.append([ws13.cell(r, c).value for c in range(1, 19)])

    prioritarias = []
    for c in rojas_live:
        p_caz = puente.get(c["symbol"], {})
        wins_h = _a_int_seguro(p_caz.get("wins_hist_e1"), 0)
        ruta = "🟢->🟡->🔴" if p_caz.get("paso_por_verde_cazador") else "🟢->🔴"
        proc = f"🔥 ESPEJO E1 ({c['prob_e1']:.0f}%) • Cazador + Escalada ({c['rep_e1']}x | {wins_h} Win)"
        falta = f"⏳ Pre-Limit ({c['checks_ok']}/6) • Falta: {c['faltantes_txt']}" if c["checks_ok"] < 6 else "🟢 6/6 DISPARO LISTO"
        prioritarias.append([
            0,
            c["base"],
            ruta,
            proc,
            c["ob_ratio"],
            c["vol_surge"],
            c["rsi_1h"],
            c["spread_ma_pct"],
            c["rep_e1"],
            c["vol_ratio_15m"],
            None,
            None,
            falta,
            c["precio"],
            round(c["sl_prec"], 8),
            None,
            None,
            c.get("motivo_15m") or "Sincronizada Espejo E1",
        ])

    all_rows = prioritarias + existing
    for idx, rvals in enumerate(all_rows, start=7):
        ws13.cell(idx, 1).value = idx - 6
        for col_i in (2, 3, 4, 5, 6, 7, 8, 9, 10, 13, 14, 18):
            ws13.cell(idx, col_i).value = _valor_celda_seguro(rvals[col_i - 1])
        ws13.cell(idx, 11).value = f"=ROUND(((IF(E{idx}>=$E$4,1,0)+IF(F{idx}>=$F$4,1,0)+IF(AND(G{idx}>=$G$4,G{idx}<=68),1,0)+IF(H{idx}<=$H$4,1,0)+IF(I{idx}>=$I$4,1,0)+IF(J{idx}>=$J$4,1,0))/6),2)"
        ws13.cell(idx, 12).value = f'=IF(K{idx}>=1,"🟢 DISPARO DE PRECISIÓN (COMPRAR MERCADO AHORA)",IF(K{idx}>=0.66,"🟡 PRE-GATILLO LIMIT (50% SPOT + 50% -1.8%)","🔴 EN COMPRESIÓN (ESPERAR CIERRE 15M)"))'
        sl_val = _a_float_seguro(rvals[14], 0.0)
        ws13.cell(idx, 15).value = _valor_celda_seguro(sl_val) if sl_val > 0 else f"=N{idx}*(1+$O$4)"
        ws13.cell(idx, 16).value = f"=N{idx}*(1+$P$4)"
        ws13.cell(idx, 17).value = f"=N{idx}*(1+$Q$4)"

    for r_clear in range(7 + len(all_rows), old_max_row + 1):
        for c_clear in range(1, 19):
            ws13.cell(r_clear, c_clear).value = None

def _sincronizar_top_operativo_y_paneles(
    wb: openpyxl.Workbook,
    candidatos: list,
    clean_rows: list,
    mapa_mkt: dict,
    puente: dict,
    reg: dict,
    aud_ama: dict,
) -> None:
    n_spot = len(mapa_mkt or {})

    if "0_TOP_OPERATIVO_MATRIZ" in wb.sheetnames:
        ws0 = wb["0_TOP_OPERATIVO_MATRIZ"]
        ws0["A2"].value = f"Universo auditado: {n_spot} monedas Spot en vivo | Solo monedas antes de explosión (Var 24h < +12%)."

        operativas = []
        vistos = set()
        for c in (candidatos or []):
            b = c["base"].upper()
            if c["etapa"] == "INVESTIGACION_AMARILLA" or (c["pct_24h"] >= MAX_VAR_24H_ANTES_EXPLOSION and not c.get("seguimiento_obligatorio")):
                continue
            vistos.add(b)
            p_caz = puente.get(c["symbol"], {})
            ruta = "🟢->🟡->🔴" if (c["etapa"] == "ROJO" and p_caz.get("paso_por_verde_cazador")) else ("🟢->🔴" if c["etapa"] == "ROJO" else "🟢->🟡")
            operativas.append({
                "base": b,
                "etapa": c["etapa"],
                "ruta": ruta,
                "senal": f"⏳ Pre-Limit ({c['checks_ok']}/6) • Falta: {c['faltantes_txt']}" if c["checks_ok"] < 6 else "🟢 6/6 DISPARO LISTO",
                "precision": c["precision_pct"],
                "prob_rojo": int(round(c["score_comb"])) if c["etapa"] == "ROJO" else 60,
                "prob_e1": round(c["prob_e1"], 1),
                "precio": c["precio"],
                "sl": round(c["sl_prec"], 8),
                "tp1": round(c["tp1_prec"], 8),
                "var_24h": round(c["pct_24h"] / 100.0, 4),
                "rsi_1h": c["rsi_1h"],
                "vol_surge": c["vol_surge"],
                "ob_ratio": c["ob_ratio"],
                "est_1d": c["estructura_1d"],
                "ventana": c.get("ventana_e1") or "2-4 días",
                "checks_ok": c["checks_ok"],
            })

        extras = sorted(
            [
                r for r in (clean_rows or [])
                if str(r[0]).upper() not in vistos
                and str(r[1]).upper() != "INVESTIGACION_AMARILLA"
                and _a_float_seguro(r[5], 0.0) < MAX_VAR_24H_ANTES_EXPLOSION
            ],
            key=lambda x: (str(x[1]).upper() == "ROJO", _a_float_seguro(x[3], 0.0)),
            reverse=True,
        )
        for r in extras:
            if len(operativas) >= 10:
                break
            b = str(r[0]).upper()
            et = str(r[1]).upper()
            p_act = _a_float_seguro(r[4], 0.0)
            operativas.append({
                "base": b,
                "etapa": et,
                "ruta": "🟢->🔴" if et == "ROJO" else "🟢->🟡",
                "senal": f"Score {r[3]} | RSI {r[9]} | OB {r[10]}x",
                "precision": int(round(min(99.0, _a_float_seguro(r[3], 50.0)))),
                "prob_rojo": int(round(_a_float_seguro(r[3], 50.0))),
                "prob_e1": 85.0,
                "precio": p_act,
                "sl": round(_a_float_seguro(r[12], p_act * 0.965), 8),
                "tp1": round(_a_float_seguro(r[13], p_act * 1.155), 8),
                "var_24h": round(_a_float_seguro(r[5], 0.0) / 100.0, 4),
                "rsi_1h": _a_float_seguro(r[9], 50.0),
                "vol_surge": 1.0,
                "ob_ratio": _a_float_seguro(r[10], 1.1),
                "est_1d": str(r[11] or "Suelo / Base 1d"),
                "ventana": "2-4 días",
                "checks_ok": 3,
            })

        for idx in range(1, 11):
            row_i = 4 + idx
            if idx <= len(operativas):
                op = operativas[idx - 1]
                es_top5 = idx <= 5 and op["etapa"] == "ROJO"
                estado_emb = (
                    f"🔥 TOP 5 OPERAR (#{idx}) • ROJA PRECISIÓN ({op['checks_ok']}/6)"
                    if es_top5
                    else f"👁️ TOP 10 POTENCIAL (#{idx}) • VIGILAR GATILLO"
                )
                vals_0 = [
                    idx,
                    idx if es_top5 else "-",
                    op["base"],
                    op["ruta"],
                    estado_emb,
                    op["senal"],
                    op["precision"],
                    op["prob_rojo"],
                    op["prob_e1"],
                    op["precio"],
                    op["sl"],
                    op["tp1"],
                    op["var_24h"],
                    op["rsi_1h"],
                    op["vol_surge"],
                    op["ob_ratio"],
                    op["est_1d"],
                    op["ventana"],
                ]
                for c_i, v_i in enumerate(vals_0, start=1):
                    ws0.cell(row_i, c_i).value = _valor_celda_seguro(v_i)
            else:
                for c_i in range(1, 19):
                    ws0.cell(row_i, c_i).value = None

    total_auditadas_7 = 345
    if "7_AUDITORIA_ESTADOS_Y_ROTACION" in wb.sheetnames:
        ws7 = wb["7_AUDITORIA_ESTADOS_Y_ROTACION"]
        tot_v, tot_a, tot_r = 0, 0, 0
        gan_v, gan_a, gan_r = 0, 0, 0
        act_v, act_a, act_r = 0, 0, 0

        for r in range(11, ws7.max_row + 1):
            mon = str(ws7.cell(r, 2).value or "").strip().upper()
            if not mon:
                continue
            sym, _ = _normalizar_sym_base(mon)
            r_reg = reg.get(sym, {})
            mkt = mapa_mkt.get(sym, {})

            col_actual = str(r_reg.get("color_actual") or ws7.cell(r, 3).value or "").strip().upper()
            if col_actual in ("VERDE", "AMARILLO", "ROJO", "INVESTIGACION_AMARILLA"):
                ws7.cell(r, 3).value = col_actual

            est_actual = str(ws7.cell(r, 4).value or "").strip().upper()
            if col_actual == "INVESTIGACION_AMARILLA":
                ws7.cell(r, 4).value = "INVESTIGACION"
                est_actual = "INVESTIGACION"
            elif "GANADOR" in str(r_reg.get("estado") or "").upper():
                ws7.cell(r, 4).value = "GANADORA"
                est_actual = "GANADORA"

            p_base = _a_float_seguro(r_reg.get("precio_verde") or r_reg.get("precio_inicial_ref"), 0.0)
            p_live = float(mkt.get("precio_f", 0.0)) if mkt else 0.0
            if p_base > 0 and p_live > 0:
                ret_live = round((p_live - p_base) / p_base, 4)
                ws7.cell(r, 6).value = _valor_celda_seguro(ret_live)
                prev_max = _leer_celda_pct_excel(ws7, r, 7, ret_live * 100.0) / 100.0
                if ret_live > prev_max:
                    ws7.cell(r, 7).value = _valor_celda_seguro(ret_live)

            sem_f = str(ws7.cell(r, 3).value or "").strip().upper()
            es_gan_fila = "GANADOR" in est_actual
            if sem_f == "VERDE":
                tot_v += 1
                if es_gan_fila:
                    gan_v += 1
                elif est_actual == "PENDIENTE":
                    act_v += 1
            elif sem_f in ("AMARILLO", "INVESTIGACION_AMARILLA"):
                tot_a += 1
                if es_gan_fila:
                    gan_a += 1
                elif est_actual == "PENDIENTE":
                    act_a += 1
            elif sem_f == "ROJO":
                tot_r += 1
                if es_gan_fila:
                    gan_r += 1
                elif est_actual == "PENDIENTE":
                    act_r += 1

        if (tot_v + tot_a + tot_r) > 0:
            ws7.cell(5, 2).value = tot_v
            ws7.cell(6, 2).value = tot_a
            ws7.cell(7, 2).value = tot_r
            ws7.cell(5, 3).value = gan_v
            ws7.cell(6, 3).value = gan_a
            ws7.cell(7, 3).value = gan_r
        ws7.cell(5, 5).value = act_v
        ws7.cell(6, 5).value = act_a
        ws7.cell(7, 5).value = act_r
        total_auditadas_7 = sum(_a_int_seguro(ws7.cell(rr, 2).value, 0) for rr in (5, 6, 7))
        ws7["A2"].value = f"Base única consolidada: {total_auditadas_7} monedas Spot auditadas en vivo (alimenta el cuadro resumen de 8_RESUMEN_VER_AMA_ROJ)."

    if "8_RESUMEN_VER_AMA_ROJ" in wb.sheetnames:
        ws8 = wb["8_RESUMEN_VER_AMA_ROJ"]
        ws8["A2"].value = f"Universo completo de {total_auditadas_7} monedas auditadas sin duplicados ni invalidadas."

        verdes_c = [c for c in (candidatos or []) if c["etapa"] == "VERDE"]
        if verdes_c:
            v0 = verdes_c[0]
            ws8.cell(5, 3).value = v0["base"]
            ws8.cell(5, 4).value = "🟢 VERDE"
            ws8.cell(5, 5).value = _valor_celda_seguro(v0["precio"])
            ws8.cell(5, 6).value = _valor_celda_seguro(round(v0.get("ret_ref_pct", 0.0) / 100.0, 4))
            ws8.cell(5, 7).value = _valor_celda_seguro(round(v0["pct_24h"] / 100.0, 4))
            ws8.cell(5, 8).value = int(round(v0["score_comb"]))
            ws8.cell(5, 9).value = v0.get("motivo_15m") or f"Score {v0['score_comb']:.1f}"

        amas_validas = [c for c in (candidatos or []) if c["etapa"] == "AMARILLO"]
        if amas_validas:
            a0 = amas_validas[0]
            ws8.cell(6, 3).value = a0["base"]
            ws8.cell(6, 4).value = "🟢->🟡"
            ws8.cell(6, 5).value = _valor_celda_seguro(a0["precio"])
            ws8.cell(6, 6).value = _valor_celda_seguro(round(a0.get("ret_ref_pct", 0.0) / 100.0, 4))
            ws8.cell(6, 7).value = _valor_celda_seguro(round(a0["pct_24h"] / 100.0, 4))
            ws8.cell(6, 8).value = int(round(a0["score_comb"]))
            ws8.cell(6, 9).value = a0.get("motivo_amarilla") or a0.get("motivo_15m")
        else:
            valid_syms = [
                s for s, info in (aud_ama or {}).items()
                if info.get("Cumple_Regla_Nueva") and s in (mapa_mkt or {})
            ]
            if valid_syms:
                s_best = valid_syms[0]
                m_b = mapa_mkt[s_best]
                ws8.cell(6, 3).value = m_b["base"]
                ws8.cell(6, 4).value = "🟢->🟡"
                ws8.cell(6, 5).value = _valor_celda_seguro(m_b["precio_f"])
                ws8.cell(6, 7).value = _valor_celda_seguro(round(m_b["pct_24h"] / 100.0, 4))
                ws8.cell(6, 9).value = "AMARILLA_VALIDA (Cazador + Pre-Exp VERDE)"

        rojas_top = [c for c in (candidatos or []) if c["etapa"] == "ROJO"]
        for i_r in range(5):
            rr = 7 + i_r
            if i_r < len(rojas_top):
                r_c = rojas_top[i_r]
                p_caz = puente.get(r_c["symbol"], {})
                ws8.cell(rr, 3).value = r_c["base"]
                ws8.cell(rr, 4).value = "🟢->🟡->🔴" if p_caz.get("paso_por_verde_cazador") else "🟢->🔴"
                ws8.cell(rr, 5).value = _valor_celda_seguro(r_c["precio"])
                ws8.cell(rr, 6).value = _valor_celda_seguro(round(r_c.get("ret_ref_pct", 0.0) / 100.0, 4))
                ws8.cell(rr, 7).value = _valor_celda_seguro(round(r_c["pct_24h"] / 100.0, 4))
                ws8.cell(rr, 8).value = r_c["precision_pct"]
                ws8.cell(rr, 9).value = (
                    f"⏳ Pre-Limit ({r_c['checks_ok']}/6) • Falta: {r_c['faltantes_txt']}"
                    if r_c["checks_ok"] < 6
                    else "🟢 6/6 DISPARO LISTO"
                )
            else:
                for cc in range(3, 10):
                    ws8.cell(rr, cc).value = None

        if "7_AUDITORIA_ESTADOS_Y_ROTACION" in wb.sheetnames:
            ws7 = wb["7_AUDITORIA_ESTADOS_Y_ROTACION"]
            for off in range(3):
                ws8.cell(18 + off, 2).value = ws7.cell(5 + off, 2).value
                ws8.cell(18 + off, 3).value = ws7.cell(5 + off, 3).value

def _actualizar_hoja_historial_amarillas(wb: openpyxl.Workbook, aud_ama: dict, ts_now: str) -> None:
    if HOJA_ORDEN_AMARILLAS in wb.sheetnames:
        del wb[HOJA_ORDEN_AMARILLAS]
    ws = wb.create_sheet(title=HOJA_ORDEN_AMARILLAS)

    items = list((aud_ama or {}).values())
    total_ama = len(items)
    con_verde_prev = sum(1 for x in items if x.get("Verde_Antes_1ra_Ama") == "SI")
    sin_verde_prev = total_ama - con_verde_prev
    directas_ama = sum(1 for x in items if x.get("Clasificacion_Historial") == "INVESTIGACION_DIRECTA_AMARILLA")
    desde_roja = sum(1 for x in items if x.get("Clasificacion_Historial") == "INVESTIGACION_DESDE_ROJA")
    pasaron_roja = sum(1 for x in items if x.get("Paso_A_Roja") == "SI")
    ganadoras_ama = sum(1 for x in items if x.get("Ganadora_8Pct") == "SI")
    ganadoras_en_roja = sum(1 for x in items if x.get("Paso_A_Roja") == "SI" and x.get("Ganadora_8Pct") == "SI")
    efect_total = round((ganadoras_ama / total_ama) * 100.0, 1) if total_ama > 0 else 0.0
    efect_roja = round((ganadoras_en_roja / pasaron_roja) * 100.0, 1) if pasaron_roja > 0 else 0.0

    ws["A1"] = f"REGISTRO HISTÓRICO DE MONEDAS AMARILLAS DESDE OCTUBRE — PROCEDENCIA Y RESULTADOS ({ts_now} ART)"
    ws["A2"] = "Regla vigente: ninguna moneda pasa a AMARILLA si no transitó primero por Cazador Táctico y Pre-Explosión en VERDE. Las sin VERDE previo quedan en INVESTIGACIÓN."

    ws["A4"] = "MÉTRICA AUDITORÍA AMARILLAS (DESDE OCTUBRE)"
    ws["B4"] = "CANTIDAD"
    ws["C4"] = "DETALLE / PORCENTAJE"

    resumen_rows = [
        ("1. Total monedas amarillas registradas desde octubre", total_ama, "100.0% del universo amarillo auditado"),
        ("2. Proceso VERDE -> AMARILLO (con VERDE previo válido)", con_verde_prev, f"{round((con_verde_prev / total_ama) * 100.0, 1) if total_ama else 0.0}% del total amarillo"),
        ("3. Aparecieron sin VERDE previo (en INVESTIGACIÓN)", sin_verde_prev, f"{directas_ama} directas en AMARILLA + {desde_roja} invertidas desde ROJA"),
        ("4. Amarillas que escalaron a ROJA (A -> R / V -> A -> R)", pasaron_roja, f"{round((pasaron_roja / total_ama) * 100.0, 1) if total_ama else 0.0}% llegaron a etapa ROJA"),
        ("5. Amarillas GANADORAS (>= +8.0% retorno máximo)", ganadoras_ama, f"Efectividad total: {efect_total}% | En las que pasaron a ROJA: {ganadoras_en_roja}/{pasaron_roja} ({efect_roja}%)"),
    ]
    for idx_r, (m_lbl, m_val, m_det) in enumerate(resumen_rows, start=5):
        ws.cell(row=idx_r, column=1, value=m_lbl)
        ws.cell(row=idx_r, column=2, value=_valor_celda_seguro(m_val))
        ws.cell(row=idx_r, column=3, value=m_det)

    headers = [
        "Moneda", "Clasificacion_Historial", "Procedencia",
        "Paso_Por_Verde_En_Cazador", "Verde_Antes_1ra_Ama",
        "Paso_Por_Verde_Pre_Explosion", "Paso_A_Roja",
        "Estado_Resultado", "Retorno_Actual_Pct", "Retorno_Maximo_Pct",
        "Ganadora_8Pct", "Ganadora_15_5Pct", "Regla_Nueva_Amarilla",
        "Total_Regs", "1ra_Fecha", "1ra_Cat", "1ra_Ama_Fecha",
        "Ult_Fecha", "Ult_Hora", "Ult_Cat", "Secuencia_Etapas"
    ]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=11, column=col_idx, value=h)

    orden_prio = {
        "VALIDA_VERDE_PREVIO": 0,
        "INVESTIGACION_DIRECTA_AMARILLA": 1,
        "INVESTIGACION_DESDE_ROJA": 2,
    }
    filas = sorted(
        items,
        key=lambda d: (
            orden_prio.get(d.get("Clasificacion_Historial", ""), 9),
            d.get("Ganadora_8Pct", "NO") != "SI",
            d.get("Paso_A_Roja", "NO") != "SI",
            str(d.get("Moneda", "")),
        ),
    )
    for r_idx, item in enumerate(filas):
        excel_r = 12 + r_idx
        for c_idx, h in enumerate(headers, start=1):
            ws.cell(row=excel_r, column=c_idx, value=_valor_celda_seguro(item.get(h, "")))

def _actualizar_hoja_historial_rojas(wb: openpyxl.Workbook, aud_roj: dict, ts_now: str) -> None:
    if not aud_roj:
        return
    if HOJA_ORDEN_ROJAS in wb.sheetnames:
        del wb[HOJA_ORDEN_ROJAS]
    ws = wb.create_sheet(title=HOJA_ORDEN_ROJAS)

    items = list(aud_roj.values())
    total_roj = len(items)

    def _stats_grupo(sub_items: list) -> tuple:
        cnt = len(sub_items)
        gan = sum(1 for x in sub_items if x.get("Ganadora_8Pct") == "SI")
        pct_u = round((cnt / total_roj) * 100.0, 1) if total_roj > 0 else 0.0
        pct_g = round((gan / cnt) * 100.0, 1) if cnt > 0 else 0.0
        return cnt, pct_u, gan, pct_g

    g_3proc = [x for x in items if x.get("Patron_Evolucion") == "3_PROCESOS (V->A->R)"]
    g_a_r = [x for x in items if x.get("Patron_Evolucion") == "ROJA_DESDE_AMARILLA (A->R)"]
    g_v_r = [x for x in items if x.get("Patron_Evolucion") == "ROJA_DESDE_VERDE (V->R)"]
    g_dir_rot = [x for x in items if x.get("Patron_Evolucion") == "ROJA_DIRECTA_CON_ROTACION"]
    g_dir_1 = [x for x in items if x.get("Patron_Evolucion") == "INVESTIGACION_ROJA_DIRECTA"]
    g_dir_tot = g_dir_rot + g_dir_1

    ws["A1"] = f"REGISTRO HISTÓRICO DE MONEDAS ROJAS DESDE OCTUBRE — PROCEDENCIA, PROCESO Y GANADORAS ({ts_now} ART)"
    ws["A2"] = f"Trazabilidad limpia de {total_roj} monedas únicas catalogadas en ROJA, separadas por recorrido desde Cazador Táctico para comparar efectividad contra ganadoras (>=+8%)."

    ws["A4"] = "CATEGORÍA / RECORRIDO DE MONEDAS ROJAS"
    ws["B4"] = "CANTIDAD"
    ws["C4"] = "% DEL TOTAL ROJAS"
    ws["D4"] = "GANADORAS (>=+8%)"
    ws["E4"] = "% EFECTIVIDAD GANADORA"
    ws["F4"] = "DIAGNÓSTICO DE PROCEDENCIA"

    c_tot, pu_tot, g_tot, pg_tot = _stats_grupo(items)
    c_3p, pu_3p, g_3p, pg_3p = _stats_grupo(g_3proc)
    c_vr, pu_vr, g_vr, pg_vr = _stats_grupo(g_v_r)
    c_ar, pu_ar, g_ar, pg_ar = _stats_grupo(g_a_r)
    c_dt, pu_dt, g_dt, pg_dt = _stats_grupo(g_dir_tot)
    c_dr, pu_dr, g_dr, pg_dr = _stats_grupo(g_dir_rot)
    c_d1, pu_d1, g_d1, pg_d1 = _stats_grupo(g_dir_1)

    resumen_rojas = [
        ("TOTAL MONEDAS ROJAS ÚNICAS AUDITADAS", c_tot, pu_tot, g_tot, pg_tot, "Universo completo con al menos 1 registro ROJO desde octubre"),
        ("1. Proceso completo 3_PROCESOS (V -> A -> R)", c_3p, pu_3p, g_3p, pg_3p, "Cumplieron los 3 escalones en orden estricto desde VERDE (HOLO)"),
        ("2. Escalada directa desde VERDE (V -> R)", c_vr, pu_vr, g_vr, pg_vr, "Nacieron en VERDE en Cazador Táctico y saltaron a ROJA sin pausa en AMARILLA"),
        ("3. Escalada desde AMARILLA sin VERDE previo (A -> R)", c_ar, pu_ar, g_ar, pg_ar, "Nacieron en AMARILLA (>=60%) y luego subieron a ROJA"),
        ("4. Directas en ROJA (Total sin VERDE ni AMARILLA previo)", c_dt, pu_dt, g_dt, pg_dt, "Entraron directo en ROJA (>=90%) en su primer registro en Cazador Táctico"),
        ("   4a. ROJA_DIRECTA_CON_ROTACION (>=2 registros)", c_dr, pu_dr, g_dr, pg_dr, "Nacieron en ROJA y sostuvieron recurrencia en 2 o más cortes"),
        ("   4b. INVESTIGACION_ROJA_DIRECTA (1 solo registro)", c_d1, pu_d1, g_d1, pg_d1, "Pico aislado de un único corte sin revalidación posterior"),
    ]
    for idx_r, (lbl, cnt, pu, gan, pg, diag) in enumerate(resumen_rojas, start=5):
        ws.cell(row=idx_r, column=1, value=lbl)
        ws.cell(row=idx_r, column=2, value=_valor_celda_seguro(cnt))
        ws.cell(row=idx_r, column=3, value=f"{pu}%")
        ws.cell(row=idx_r, column=4, value=_valor_celda_seguro(gan))
        ws.cell(row=idx_r, column=5, value=f"{pg}%")
        ws.cell(row=idx_r, column=6, value=diag)

    headers = [
        "Moneda", "Patron_Evolucion", "Accion_Operativa", "Completo_3_Procesos",
        "Paso_Por_Verde", "Paso_Por_Amarilla",
        "Estado_Resultado", "Retorno_Actual_Pct", "Retorno_Maximo_Pct",
        "Ganadora_8Pct", "Ganadora_15_5Pct", "Snap_OB", "Snap_Vol1h",
        "Snap_Vol15m", "Snap_RSI1h", "Snap_Spread15m",
        "Total_Regs", "Veces_Roja", "1ra_Fecha", "1ra_Cat", "1ra_Roja_Fecha",
        "Ult_Fecha", "Ult_Hora", "Ult_Cat", "Secuencia_Etapas"
    ]
    for col_idx, h in enumerate(headers, start=1):
        ws.cell(row=13, column=col_idx, value=h)

    filas = sorted(
        items,
        key=lambda d: (
            d.get("prio_ord", 9),
            d.get("Ganadora_8Pct", "NO") != "SI",
            -int(d.get("Total_Regs", 0)),
            str(d.get("Moneda", "")),
        ),
    )
    for r_idx, item in enumerate(filas):
        excel_r = 14 + r_idx
        for c_idx, h in enumerate(headers, start=1):
            ws.cell(row=excel_r, column=c_idx, value=_valor_celda_seguro(item.get(h, "")))

def _actualizar_hoja_patrones_ganadoras_vs_rojas(
    wb: openpyxl.Workbook,
    aud_roj: dict,
    ganadoras_hist: list,
    reg: dict,
    ts_now: str,
) -> dict:
    if HOJA_PATRONES_CRUCE in wb.sheetnames:
        del wb[HOJA_PATRONES_CRUCE]
    ws = wb.create_sheet(title=HOJA_PATRONES_CRUCE)

    items = list((aud_roj or {}).values())
    ws["A1"] = f"COMPARATIVA DE PATRONES: GANADORAS VS PRE-EXPLOSIÓN ROJA ({ts_now} ART)"
    ws["A2"] = "Evalúa efectividad (>= +8.0% y >= +15.5%) por recorrido, recurrencia en ROJA y métricas técnicas congeladas al entrar en ROJA."

    ws["A4"] = "TRAMO RECURRENCIA EN ROJA"
    ws["B4"] = "MONEDAS"
    ws["C4"] = "GANADORAS >=+8%"
    ws["D4"] = "% EFECTIVIDAD >=+8%"
    ws["E4"] = "GANADORAS >=+15.5%"
    ws["F4"] = "NOTA MUESTRA"

    tramos = [
        ("1 vez", lambda v: v == 1),
        ("2 veces", lambda v: v == 2),
        ("3-4 veces", lambda v: 3 <= v <= 4),
        ("5-10 veces", lambda v: 5 <= v <= 10),
        (">10 veces", lambda v: v > 10),
    ]
    for idx_t, (lbl_t, fn_t) in enumerate(tramos, start=5):
        sub_t = [x for x in items if fn_t(_a_int_seguro(x.get("Veces_Roja"), 0))]
        cnt_t = len(sub_t)
        w8_t = sum(1 for x in sub_t if x.get("Ganadora_8Pct") == "SI")
        w15_t = sum(1 for x in sub_t if x.get("Ganadora_15_5Pct") == "SI")
        ef8_t = round((w8_t / cnt_t) * 100.0, 1) if cnt_t > 0 else 0.0
        nota_m = "Muestra chica (n<10)" if cnt_t < 10 else "Muestra consolidada"
        ws.cell(idx_t, 1, lbl_t)
        ws.cell(idx_t, 2, cnt_t)
        ws.cell(idx_t, 3, w8_t)
        ws.cell(idx_t, 4, f"{ef8_t}%")
        ws.cell(idx_t, 5, w15_t)
        ws.cell(idx_t, 6, nota_m)

    con_snap = [x for x in items if x.get("Snap_OB") not in ("", None)]
    n_snap = len(con_snap)
    ws["A11"] = "FILTRO TÉCNICO (SNAPSHOT INICIAL EN ROJA)"
    ws["B11"] = "MONEDAS"
    ws["C11"] = "GANADORAS >=+8%"
    ws["D11"] = "% EFECTIVIDAD >=+8%"
    ws["E11"] = "DIAGNÓSTICO DE PRECISIÓN"

    def _eval_snap(nombre_f, pred):
        sub_s = [x for x in con_snap if pred(x)]
        n_s = len(sub_s)
        g_s = sum(1 for x in sub_s if x.get("Ganadora_8Pct") == "SI")
        ef_s = round((g_s / n_s) * 100.0, 1) if n_s > 0 else 0.0
        cautela = " (muestra chica)" if n_s < 10 else ""
        return nombre_f, n_s, g_s, f"{ef_s}%", f"Base snapshot n={n_s}{cautela}"

    filtros_snap = [
        _eval_snap("Base con snapshot ROJA", lambda x: True),
        _eval_snap("OB >= 1.43x", lambda x: _a_float_seguro(x.get("Snap_OB"), 0.0) >= 1.43),
        _eval_snap("OB < 1.43x", lambda x: _a_float_seguro(x.get("Snap_OB"), 0.0) < 1.43),
        _eval_snap("RSI 1h entre 33 y 68", lambda x: 33.0 <= _a_float_seguro(x.get("Snap_RSI1h"), 50.0) <= 68.0),
        _eval_snap("OB >= 1.43x + RSI [33..68] + Spread <= 2.20%", lambda x: (
            _a_float_seguro(x.get("Snap_OB"), 0.0) >= 1.43
            and 33.0 <= _a_float_seguro(x.get("Snap_RSI1h"), 50.0) <= 68.0
            and _a_float_seguro(x.get("Snap_Spread15m"), 9.99) <= 2.20
        )),
    ]
    for idx_f, fvals in enumerate(filtros_snap, start=12):
        for c_i, val_f in enumerate(fvals, start=1):
            ws.cell(idx_f, c_i, _valor_celda_seguro(val_f))

    headers_det = [
        "Moneda", "Patron_Evolucion", "Veces_Roja", "Retorno_Maximo_Pct",
        "Ganadora_8Pct", "Ganadora_15_5Pct", "Snap_OB", "Snap_RSI1h",
        "Snap_Vol1h", "Snap_Vol15m", "Diagnostico_Resultado"
    ]
    for c_i, h in enumerate(headers_det, start=1):
        ws.cell(18, c_i, h)

    orden_det = sorted(
        items,
        key=lambda d: (
            d.get("Ganadora_8Pct", "NO") != "SI",
            -_a_float_seguro(d.get("Retorno_Maximo_Pct"), 0.0),
            str(d.get("Moneda", "")),
        ),
    )
    for idx_d, d in enumerate(orden_det[:60], start=19):
        ob_v = _a_float_seguro(d.get("Snap_OB"), -1.0)
        rsi_v = _a_float_seguro(d.get("Snap_RSI1h"), -1.0)
        if d.get("Ganadora_8Pct") == "SI":
            diag_r = "GANADORA CONFIRMADA (>=+8%)"
        elif ob_v >= 0 and ob_v < 1.43:
            diag_r = "NO_CONVERSION: OB_Debil (<1.43x)"
        elif rsi_v > 68.0:
            diag_r = "NO_CONVERSION: RSI_Sobreextendido (>68)"
        elif d.get("Patron_Evolucion") == "ROJA_DESDE_AMARILLA (A->R)":
            diag_r = "NO_CONVERSION: Escalada A->R sin VERDE previo"
        else:
            diag_r = "NO_CONVERSION: Sin gatillo explosivo >=+8%"

        row_d = [
            d.get("Moneda", ""),
            d.get("Patron_Evolucion", ""),
            d.get("Veces_Roja", 0),
            d.get("Retorno_Maximo_Pct", 0.0),
            d.get("Ganadora_8Pct", "NO"),
            d.get("Ganadora_15_5Pct", "NO"),
            d.get("Snap_OB", ""),
            d.get("Snap_RSI1h", ""),
            d.get("Snap_Vol1h", ""),
            d.get("Snap_Vol15m", ""),
            diag_r,
        ]
        for c_i, val_d in enumerate(row_d, start=1):
            ws.cell(idx_d, c_i, _valor_celda_seguro(val_d))

    return {
        "rojas_auditadas": len(items),
        "rojas_con_snapshot_tecnico": n_snap,
        "ganadoras_rojas_8pct": sum(1 for x in items if x.get("Ganadora_8Pct") == "SI"),
        "ganadoras_rojas_15_5pct": sum(1 for x in items if x.get("Ganadora_15_5Pct") == "SI"),
        "ganadoras_hist_total": len(ganadoras_hist or []),
        "monedas_en_registro_verdes": len(reg or {}),
    }

def _actualizar_hoja_diagnostico_integridad(wb: openpyxl.Workbook, ts_now: str, integ: dict) -> None:
    hoja_diag = "AUDIT_DIAGNOSTICO"
    if hoja_diag in wb.sheetnames:
        del wb[hoja_diag]
    ws_d = wb.create_sheet(title=hoja_diag)
    ws_d["A1"] = f"AUDITORÍA DE INTEGRIDAD DEL LIBRO ({VERSION_TAG} • {ts_now} ART)"
    ws_d["A2"] = "Hoja"
    ws_d["B2"] = "Filas"
    ws_d["C2"] = "Columnas"
    ws_d["D2"] = "Estado / Control Reloj"

    r_ptr = 3
    for sname in wb.sheetnames:
        if sname == hoja_diag:
            continue
        s_ws = wb[sname]
        estado_s = "OK — Sincronizada"
        if sname == HOJA_GANADORAS_HIST:
            estado_s = f"OK — {integ.get('ganadoras_3_hoy', 0)} hist | {integ.get('ganadoras_dia_00h', 0)} hoy (00h ART)"
        elif sname == "2_CANDIDATAS_PRE_EXPLOSION":
            estado_s = f"OK — {integ.get('candidatas_2', 0)} candidatas únicas deduplicadas"
        elif sname == HOJA_ORDEN_AMARILLAS:
            estado_s = f"OK — {integ.get('amarillas_14', 0)} amarillas auditadas"
        elif sname == HOJA_ORDEN_ROJAS:
            estado_s = f"OK — {integ.get('rojas_15', 0)} rojas únicas ({integ.get('rojas_con_snapshot_16', 0)} con snapshot)"
        ws_d.cell(r_ptr, 1, sname)
        ws_d.cell(r_ptr, 2, s_ws.max_row)
        ws_d.cell(r_ptr, 3, s_ws.max_column)
        ws_d.cell(r_ptr, 4, estado_s)
        r_ptr += 1

def _actualizar_excel_sincronizado(ctx: dict, candidatos: list) -> None:
    excel_path = _asegurar_excel_pre_file()
    if not os.path.exists(excel_path):
        log.warning(f"No existe {excel_path} para actualizar.")
        return

    ts_now = str(ctx.get("ts_now") or ahora_art().strftime("%Y-%m-%d %H:%M"))
    fecha_hoy = str(ctx.get("fecha_hoy") or ahora_art().strftime("%Y-%m-%d"))
    mapa_mkt = ctx.get("mapa_mkt") or {}
    activos = ctx.get("activos") or set()
    n_spot = len(mapa_mkt)
    aud_ama = ctx.get("auditoria_amarillas") or {}
    aud_roj = ctx.get("auditoria_rojas") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    puente = ctx.get("puente_cazador") or {}

    ganadoras_hist = _cargar_historial_ganadoras_excel(reg, mapa_mkt)
    ctx["ganadoras_hist"] = ganadoras_hist
    ganadoras_dia_unif = _calcular_ganadoras_dia_unificadas(ctx, ganadoras_hist)
    _enriquecer_auditorias_con_resultados(aud_ama, aud_roj, reg, mapa_mkt, excel_path, ganadoras_hist)

    try:
        wb = openpyxl.load_workbook(excel_path)
        for sh_name in wb.sheetnames:
            ws = wb[sh_name]
            val_a1 = ws["A1"].value
            if isinstance(val_a1, str) and "ART" in val_a1:
                nuevo_a1 = re.sub(r"\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}(?::\d{2})?\s+ART", f"{ts_now} ART", val_a1)
                nuevo_a1 = re.sub(r"\d+\s+MONEDAS", f"{n_spot} MONEDAS", nuevo_a1)
                ws["A1"].value = nuevo_a1

        clean_rows = []
        if "2_CANDIDATAS_PRE_EXPLOSION" in wb.sheetnames:
            ws2 = wb["2_CANDIDATAS_PRE_EXPLOSION"]
            clean_rows = _limpiar_y_deduplicar_hoja_candidatas(ws2, candidatos, aud_ama, reg, puente, activos)

        stats_gan = _actualizar_hoja_ganadoras_hoy(wb, ganadoras_hist, candidatos, reg, ts_now, fecha_hoy, ganadoras_dia_unif)
        ctx["stats_ganadoras"] = stats_gan

        aptas_dedup = sum(1 for r in clean_rows if str(r[2] or "").strip().upper() in ("SÍ", "SI", "PARCIAL"))
        gatillos_15m_cnt = sum(1 for r in clean_rows if str(r[8] or "").strip().upper() in ("SÍ", "SI"))
        ganadoras_hoy_cnt = len(ganadoras_dia_unif)

        if "1_RESUMEN_EJECUTIVO" in wb.sheetnames:
            ws1 = wb["1_RESUMEN_EJECUTIVO"]
            ws1["A2"].value = f"Actualizado: {ts_now} ART | Modo: ESPEJO {VERSION_TAG}"
            if n_spot > 0:
                ws1["B5"].value = n_spot
            ws1["B6"].value = aptas_dedup
            ws1["B7"].value = gatillos_15m_cnt
            ws1["B8"].value = ganadoras_hoy_cnt

            top_validas = sorted(
                [r for r in clean_rows if str(r[1] or "").strip().upper() != "INVESTIGACION_AMARILLA"],
                key=lambda x: _a_float_seguro(x[3], 0.0),
                reverse=True,
            )[:5]
            top_txt = ", ".join(f"{r[0]} ({_a_float_seguro(r[3], 0.0):.1f})" for r in top_validas) if top_validas else "Sin confluencias activas"
            ws1["B10"].value = (
                f"Se detectaron {aptas_dedup} monedas aptas y {gatillos_15m_cnt} gatillos 15m activos. "
                f"Enlace Ganadoras: {stats_gan['tot_gan']} registros ({stats_gan['prom_gan_dia']}/día | Hoy 00h: {ganadoras_hoy_cnt} | Cobertura Pre-Exp: {stats_gan['cobertura_pre_pct']}% | Efectividad: {stats_gan['efectividad_pre_pct']}%). "
                f"Mayor confluencia en: {top_txt}."
            )

        _sincronizar_top_operativo_y_paneles(wb, candidatos, clean_rows, mapa_mkt, puente, reg, aud_ama)
        _actualizar_hoja_12_autopsia_ganadoras(wb, ganadoras_dia_unif, ganadoras_hist, ts_now)
        _sincronizar_hoja_precision_rojas(wb, candidatos, puente)
        _actualizar_hoja_historial_amarillas(wb, aud_ama, ts_now)
        _actualizar_hoja_historial_rojas(wb, aud_roj, ts_now)
        stats_pat = _actualizar_hoja_patrones_ganadoras_vs_rojas(wb, aud_roj, ganadoras_hist, reg, ts_now)

        ctx["integridad"] = {
            "timestamp_art": ts_now,
            "spot_cargadas": n_spot,
            "puente_e1": len(puente),
            "candidatas_2": len(clean_rows),
            "ganadoras_3_hoy": stats_gan["tot_gan"],
            "ganadoras_dia_00h": ganadoras_hoy_cnt,
            "amarillas_14": len(aud_ama),
            "rojas_15": len(aud_roj),
            "rojas_con_snapshot_16": stats_pat["rojas_con_snapshot_tecnico"],
            "aviso_ganadoras_vacio": stats_gan["vacia_en_corte"],
        }

        _actualizar_hoja_diagnostico_integridad(wb, ts_now, ctx["integridad"])
        _guardar_workbook_atomico(wb, excel_path)
        log.info(
            f"Excel '{excel_path}' sincronizado ({ts_now} ART) | "
            f"Ganadoras Hoy 00h: {ganadoras_hoy_cnt} | Hist: {stats_gan['tot_gan']} | Amarillas: {len(aud_ama)} | Rojas: {len(aud_roj)} | Snapshots ROJA: {stats_pat['rojas_con_snapshot_tecnico']}."
        )
    except Exception as e:
        log.warning(f"No se pudo actualizar '{excel_path}': {e}")

def _guardar_reporte_json(ctx: dict, candidatos: list) -> None:
    radar_activos_bases = []
    puente = ctx.get("puente_cazador") or {}
    for s in sorted(ctx.get("ultimas_cazador_syms") or []):
        base = puente.get(s, {}).get("ticker") or s.replace("USDT", "")
        if base not in radar_activos_bases:
            radar_activos_bases.append(base)

    payload = {
        "version": VERSION_TAG,
        "fecha_art": ctx.get("fecha_hoy"),
        "timestamp_art": ctx.get("ts_now"),
        "excel_sync": EXCEL_PRE_FILE,
        "integridad": ctx.get("integridad") or {},
        "universo_spot": len(ctx.get("mapa_mkt") or {}),
        "puente_consolidado": len(puente),
        "stats_ganadoras": ctx.get("stats_ganadoras") or {},
        "ganadoras_dia_unificadas": ctx.get("ganadoras_dia_unificadas") or [],
        "radar_activo_e1": radar_activos_bases,
        "amarillas_investigacion": ctx.get("amarillas_investigacion") or [],
        "doble_carril_5m": ctx.get("resumen_doble_carril") or {},
        "top_candidatos": candidatos[:15],
        "matriz_central_sync": {
            "fuente": "ETAPA_2_PRE_EXPLOSION",
            "timestamp_art": ctx.get("ts_now"),
            "excel": EXCEL_PRE_FILE,
            "universo_spot": len(ctx.get("mapa_mkt") or {}),
            "puente_e1": len(puente),
            "radar_activo_e1": radar_activos_bases,
            "stats_ganadoras": ctx.get("stats_ganadoras") or {},
            "ganadoras_dia_00h_count": len(ctx.get("ganadoras_dia_unificadas") or []),
            "integridad": ctx.get("integridad") or {},
            "candidatos_operativos": candidatos[:10],
        },
    }
    try:
        with open(REPORTE_IA_PRE_FILE, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"No se pudo guardar {REPORTE_IA_PRE_FILE}: {e}")

    aud_roj = ctx.get("auditoria_rojas") or {}
    if aud_roj:
        try:
            filas_roj = sorted(
                aud_roj.values(),
                key=lambda d: (d.get("prio_ord", 9), -int(d.get("Total_Regs", 0)), str(d.get("Moneda", ""))),
            )
            resumen_pat = {}
            for it in filas_roj:
                p = it["Patron_Evolucion"]
                resumen_pat[p] = resumen_pat.get(p, 0) + 1
            payload_rojas = {
                "version": f"{VERSION_TAG}-HISTORIAL-ROJAS",
                "generado_art": ctx.get("ts_now"),
                "monedas_rojas_unicas": len(filas_roj),
                "conteo_patrones": resumen_pat,
                "historial_monedas_rojas": [
                    {k: v for k, v in it.items() if k != "prio_ord"} for it in filas_roj
                ],
            }
            with open(HISTORIAL_PATRONES_ROJAS_FILE, "w", encoding="utf-8") as f:
                json.dump(payload_rojas, f, ensure_ascii=False, indent=2)
        except Exception as e:
            log.warning(f"No se pudo guardar {HISTORIAL_PATRONES_ROJAS_FILE}: {e}")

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
    radar_bases = sorted([
        puente.get(s, {}).get("ticker") or s.replace("USDT", "")
        for s in (ctx.get("ultimas_cazador_syms") or [])
    ])
    radar_txt = ", ".join(radar_bases[:25]) if radar_bases else "Sin activas en radar hoy"
    if len(radar_bases) > 25:
        radar_txt += f" (+{len(radar_bases) - 25} más)"
    top5 = candidatos[:5]

    inv_ama = ctx.get("amarillas_investigacion") or []
    inv_txt = ", ".join(sorted({x.get("ticker", "") for x in inv_ama if x.get("ticker")}))
    st_g = ctx.get("stats_ganadoras") or {}
    gan_dia = ctx.get("ganadoras_dia_unificadas") or []
    integ = ctx.get("integridad") or {}
    dc5 = ctx.get("resumen_doble_carril") or {}

    lineas = [
        f"<b>⚡ PRE-EXPLOSIÓN {html.escape(VERSION_TAG)}</b>",
        f"🕒 <code>{html.escape(str(ts_now))} ART</code> | Spot: <b>{n_spot}</b> | Puente E1: <b>{n_puente}</b>",
        f"🎯 Espejo E1 hoy ({len(radar_bases)}): <code>{html.escape(radar_txt)}</code>",
    ]
    if st_g:
        lineas.append(
            f"🏆 Ganadoras hoy (00h): <b>{len(gan_dia)}</b> | Hist: <b>{st_g.get('tot_gan', 0)}</b> ({st_g.get('prom_gan_dia', 0)}/día vs {st_g.get('rojas_compresion', 0)} rojas) | Cob: <b>{st_g.get('cobertura_pre_pct', 0)}%</b> | Efect: <b>{st_g.get('efectividad_pre_pct', 0)}%</b>"
        )
    if integ:
        alerta_v = " | ⚠ 3_GANADORAS_HOY vacía en corte" if integ.get("aviso_ganadoras_vacio") else ""
        lineas.append(
            f"🛡️ Integridad: Rojas <code>{integ.get('rojas_15', 0)}</code> (Snap <code>{integ.get('rojas_con_snapshot_16', 0)}</code>) | Ama <code>{integ.get('amarillas_14', 0)}</code>{html.escape(alerta_v)}"
        )
    if inv_txt:
        lineas.append(f"🔎 Amarillas en investigación (sin VERDE previo): <code>{html.escape(inv_txt)}</code>")
    lineas.append("")

    if not top5:
        lineas.append("<i>Sin candidatos técnicos activos en esta corrida.</i>")
    else:
        for idx, c in enumerate(top5, 1):
            if c["etapa"] == "ROJO":
                ico = "🔴"
            elif c["etapa"] == "AMARILLO":
                ico = "🟡"
            elif c["etapa"] == "INVESTIGACION_AMARILLA":
                ico = "🔎🟡"
            else:
                ico = "🟢"
            if c.get("via_rapida_verde"):
                tag_e1 = " [VÍA RÁPIDA VERDE]"
            elif c.get("centinela_spot"):
                tag_e1 = " [CENTINELA SPOT]"
            elif c["es_radar_e1"]:
                tag_e1 = " [ESPEJO E1]"
            elif c["en_cazador"]:
                tag_e1 = " [HISTÓRICO E1]"
            else:
                tag_e1 = ""
            ext_tag = " ⚠EXT+12%" if c["extendida_24h"] else (" ⚠CAÍDA<-6%" if c["caida_fuerte_24h"] else "")
            desc_tag = " 🏷️DESCUENTO" if c.get("modo_descuento") else (" 🔁2DO-IMPULSO" if c.get("modo_rebote") else "")
            gat = " ⚡GATILLO 15M" if c["gatillo_15m"] else ""
            lineas.append(
                f"<b>{idx}. {html.escape(c['base'])}</b> {ico}<code>{html.escape(c['etapa'])}</code>{html.escape(tag_e1)}{html.escape(ext_tag)}{html.escape(desc_tag)}{gat} | Prec <b>{c['precision_pct']}%</b> | Sc <b>{c['score_comb']:.1f}</b>"
            )
            lineas.append(
                f"   • <code>{formatear_precio(c['precio'])}</code> (24h: <code>{c['pct_24h']:+.2f}%</code>) | Blind E1: <code>{c['prob_e1']:.0f}%</code> | Rep: <code>{c['rep_e1']}x</code>"
            )
            lineas.append(
                f"   • RSI1h <code>{c['rsi_1h']:.1f}</code> | V1h/15m <code>{c['vol_surge']:.2f}x</code>/<code>{c['vol_ratio_15m']:.2f}x</code> | OB <code>{c['ob_ratio']:.2f}x</code> | ({c['checks_ok']}/6)"
            )
            estado_falta_lbl = (
                f"Estado: <b>{html.escape(c['faltantes_txt'])}</b>"
                if c.get("checks_ok", 0) >= 6 or "6/6 DISPARO LISTO" in str(c.get("faltantes_txt", ""))
                else f"Falta: <i>{html.escape(c['faltantes_txt'])}</i>"
            )
            lineas.append(
                f"   • {estado_falta_lbl} | SL <code>{formatear_precio(c['sl_prec'])}</code> (<code>{c.get('sl_dinamico_pct', -3.5):.1f}%</code>) | TP1 <code>{formatear_precio(c['tp1_prec'])}</code>"
            )

    if dc5:
        c2_top = dc5.get("carril2_top") or []
        c1_top = dc5.get("carril1_top") or []
        lineas.append("")
        lineas.append("🔭 <b>Carril 2 (Zoom 5m Rojas Comprimidas):</b>")
        if c2_top:
            for item2 in c2_top[:3]:
                lineas.append(
                    f"   • <b>{html.escape(item2['base'])}</b> [{html.escape(item2['alin_txt'])}] EMA: <code>{html.escape(item2['ema_lbl'])}</code> | MACD: <code>{html.escape(item2['macd_lbl'])}</code> | V5m: <code>{item2['vol_5m']:.2f}x</code> | BB1H: <code>{item2['bb_1h']:.1f}%</code>"
                )
        else:
            lineas.append("   • <i>Sin rojas comprimidas en ventana.</i>")

        if c1_top:
            lineas.append("🔬 <b>Carril 1 (Autopsia Ganadoras Activas / Hoy 00h):</b>")
            for item1 in c1_top[:3]:
                pat_short = str(item1.get("patron_detectado") or item1.get("ruta") or "")[:36]
                lineas.append(
                    f"   • <b>{html.escape(item1['base'])}</b> <code>+{item1['ret_real']:.1f}%</code> ({html.escape(pat_short)}) | T0: <code>{html.escape(str(item1.get('hora_ignicion_art') or '-'))}</code> | V5m: <code>{item1['v5m']:.2f}x</code>"
                )

    lineas.append("")
    lineas.append(
        f"📁 Excel sync: <code>{html.escape(EXCEL_PRE_FILE)}</code> (Hojas 0..19 unificadas)"
    )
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
    usar_topic = bool(TELEGRAM_TOPIC_ID and str(TELEGRAM_TOPIC_ID).isdigit() and str(TELEGRAM_TOPIC_ID) != "1")
    if usar_topic:
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)

    try:
        r = requests.post(f"{base_api}/sendMessage", data=payload, timeout=12)
        if r.status_code != 200 and "message_thread_id" in payload and "thread not found" in r.text.lower():
            payload.pop("message_thread_id", None)
            usar_topic = False
            r = requests.post(f"{base_api}/sendMessage", data=payload, timeout=12)
        if r.status_code == 200:
            log.info(f"Mensaje sincronizado de Pre-Explosión {VERSION_TAG} enviado a Telegram.")
        else:
            log.warning(f"Fallo al enviar mensaje a Telegram ({r.status_code}): {r.text[:250]}")
    except Exception as e:
        log.error(f"Error de red enviando mensaje a Telegram: {e}")

    if os.path.exists(EXCEL_PRE_FILE):
        try:
            doc_payload = {
                "chat_id": TELEGRAM_CHAT_ID,
                "caption": f"📊 {EXCEL_PRE_FILE} — {ctx.get('ts_now', '')} ART ({VERSION_TAG})",
            }
            if usar_topic:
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

# ==============================================================================
# 7. MÓDULO ADICIONAL EN CADENA: PRE-GATILLO 5M (FUTURO) + AUTOPSIA FORENSE (18)
# ==============================================================================
def _calcular_alineacion_5m_desde_klines(k5: list, k1h: list) -> dict:
    closes5 = [float(x[4]) for x in k5]
    highs5 = [float(x[2]) for x in k5]
    vols5 = [float(x[5]) for x in k5]

    ema7 = _calcular_ema_serie(closes5, 7)
    ema25 = _calcular_ema_serie(closes5, 25)
    ema99 = _calcular_ema_serie(closes5, 99)

    e7_now, e7_prev = ema7[-1], ema7[-2]
    e25_now, e25_prev = ema25[-1], ema25[-2]
    e99_now = ema99[-1]

    ema_alineada = (e7_now > e25_now > e99_now) and (e7_now > e7_prev) and (e25_now >= e25_prev)
    ema_cruce_inicial = (e7_now > e25_now) and (e7_now > e7_prev)

    e12 = _calcular_ema_serie(closes5, 12)
    e26 = _calcular_ema_serie(closes5, 26)
    dif = [a - b for a, b in zip(e12, e26)]
    dea = _calcular_ema_serie(dif, 9)
    hist = [d - s for d, s in zip(dif, dea)]
    macd_cruce = (dif[-1] > dea[-1]) and (hist[-1] > 0) and (hist[-1] > hist[-2])
    macd_hist_pos = (hist[-1] > 0) or (hist[-1] > hist[-2] and dif[-1] > dif[-2])

    vol_now5 = max(vols5[-3:]) if len(vols5) >= 3 else (max(vols5[-2:]) if len(vols5) >= 2 else vols5[-1])
    vol_ma5 = sum(vols5[-8:-3]) / 5.0 if len(vols5) >= 8 else (sum(vols5[-6:-1]) / 5.0 if len(vols5) >= 6 else vol_now5)
    vol_surge_5m = round(vol_now5 / vol_ma5, 2) if vol_ma5 > 0 else 1.0
    rsi_5m = calcular_rsi(closes5, 14)

    taker_ratios = [
        (float(x[9]) / float(x[5])) * 100.0
        for x in k5[-3:]
        if len(x) > 9 and float(x[5]) > 0
    ]
    taker_buy_5m_pct = round(sum(taker_ratios) / len(taker_ratios), 1) if taker_ratios else 50.0

    techo_5m = max(highs5[-14:-2]) if len(highs5) >= 14 else max(highs5[:-1])
    ruptura_5m = closes5[-1] > techo_5m if techo_5m > 0 else False

    c1h_slice = [float(x[4]) for x in k1h[-20:]]
    if c1h_slice:
        sma20_1h = sum(c1h_slice) / len(c1h_slice)
        std20_1h = math.sqrt(sum((v - sma20_1h) ** 2 for v in c1h_slice) / len(c1h_slice))
        bb_width_1h_pct = round(((4.0 * std20_1h) / sma20_1h) * 100.0, 2) if sma20_1h > 0 else 10.0
    else:
        bb_width_1h_pct = 10.0

    c1 = ema_alineada
    c2 = macd_cruce
    c3 = vol_surge_5m >= 1.50
    c4 = (45.0 <= rsi_5m <= 72.0) and ruptura_5m
    alineacion_5m = int(c1) + int(c2) + int(c3) + int(c4)

    if ema_alineada:
        ema_lbl = "ALINEADA"
    elif ema_cruce_inicial:
        ema_lbl = "CRUCE 7>25"
    elif bb_width_1h_pct <= 8.5:
        ema_lbl = "NUDO COMPRIMIDO"
    else:
        ema_lbl = "PLANA"

    if macd_cruce:
        macd_lbl = "CRUCE ALCISTA"
    elif macd_hist_pos:
        macd_lbl = "HISTOGRAMA +"
    else:
        macd_lbl = "NEUTRO / BAJISTA"

    return {
        "ok": True,
        "alineacion_5m": alineacion_5m,
        "ema_alineada_5m": ema_alineada,
        "ema_cruce_5m": ema_cruce_inicial,
        "ema_lbl_5m": ema_lbl,
        "macd_cruce_5m": macd_cruce,
        "macd_lbl_5m": macd_lbl,
        "vol_surge_5m": vol_surge_5m,
        "taker_buy_5m_pct": taker_buy_5m_pct,
        "rsi_5m": rsi_5m,
        "ruptura_5m": ruptura_5m,
        "bb_width_1h_pct": bb_width_1h_pct,
    }

def _evaluar_pregatillo_5m(session: requests.Session, symbol: str) -> dict:
    for base_url in BINANCE_SPOT_ENDPOINTS:
        try:
            r5 = session.get(
                f"{base_url}/api/v3/klines",
                params={"symbol": symbol, "interval": "5m", "limit": 110},
                timeout=8,
            )
            if r5.status_code == 429:
                time.sleep(0.35)
                continue
            r1h = session.get(
                f"{base_url}/api/v3/klines",
                params={"symbol": symbol, "interval": "1h", "limit": 30},
                timeout=8,
            )
            if r5.status_code != 200 or r1h.status_code != 200:
                continue

            k5 = r5.json()
            k1h = r1h.json()
            if len(k5) < 102 or len(k1h) < 20:
                continue

            return _calcular_alineacion_5m_desde_klines(k5, k1h)
        except Exception:
            continue

    return {
        "ok": False,
        "alineacion_5m": 0,
        "ema_alineada_5m": False,
        "ema_cruce_5m": False,
        "ema_lbl_5m": "SIN_DATO",
        "macd_cruce_5m": False,
        "macd_lbl_5m": "SIN_DATO",
        "vol_surge_5m": 0.0,
        "taker_buy_5m_pct": 50.0,
        "rsi_5m": 50.0,
        "ruptura_5m": False,
        "bb_width_1h_pct": 10.0,
    }

def _descargar_klines_paginados(
    session: requests.Session,
    symbol: str,
    interval: str,
    start_ms: int,
    end_ms: int,
    max_llamadas: int = 6,
) -> list:
    """
    Descarga velas históricas de Binance paginando por startTime/endTime sin bloqueos
    (1000 velas de 15m ~= 10.4 días por llamada; 6 llamadas cubren >60 días).
    """
    cache_key = (symbol, interval, int(start_ms // 3600000), int(end_ms // 3600000))
    with _CACHE_LOCK:
        if cache_key in _CACHE_KLINES_HIST:
            return list(_CACHE_KLINES_HIST[cache_key])

    out = []
    cur_start = int(start_ms)
    llamadas = 0
    while cur_start < end_ms and llamadas < max_llamadas:
        llamadas += 1
        chunk = None
        for base_url in BINANCE_SPOT_ENDPOINTS:
            try:
                r = session.get(
                    f"{base_url}/api/v3/klines",
                    params={
                        "symbol": symbol,
                        "interval": interval,
                        "startTime": cur_start,
                        "endTime": int(end_ms),
                        "limit": 1000,
                    },
                    timeout=9,
                )
                if r.status_code == 429:
                    time.sleep(0.35)
                    continue
                if r.status_code == 200 and isinstance(r.json(), list):
                    chunk = r.json()
                    break
            except Exception:
                continue
        if not chunk:
            break
        out.extend(chunk)
        last_open_ms = int(chunk[-1][0])
        if len(chunk) < 1000 or last_open_ms <= cur_start:
            break
        cur_start = last_open_ms + 1

    with _CACHE_LOCK:
        _CACHE_KLINES_HIST[cache_key] = list(out)
    return out

def _obtener_contexto_btc_en_t0(session: requests.Session, t0_ms: int) -> tuple:
    """
    Obtiene Var_BTC_1h_En_T0 y BTC_Estado_En_T0 en el minuto exacto del disparo T0.
    """
    if not session or not t0_ms:
        return 0.0, "BTC_NEUTRO (0.0%)"
    hora_key = int(t0_ms // 3600000)
    with _CACHE_LOCK:
        if hora_key in _CACHE_BTC_1H:
            return _CACHE_BTC_1H[hora_key]

    start_ms = t0_ms - 3 * 3600 * 1000
    end_ms = t0_ms + 3600 * 1000
    k_btc = _descargar_klines_paginados(session, "BTCUSDT", "1h", start_ms, end_ms, max_llamadas=1)
    var_btc = 0.0
    if k_btc:
        vela_t0 = min(k_btc, key=lambda x: abs(int(x[0]) - t0_ms))
        o_b = float(vela_t0[1])
        c_b = float(vela_t0[4])
        if o_b > 0:
            var_btc = round(((c_b - o_b) / o_b) * 100.0, 2)

    if var_btc <= -1.0:
        est = f"BTC_CAYENDO ({var_btc:+.2f}%)"
    elif var_btc >= 1.0:
        est = f"BTC_REBOTE ({var_btc:+.2f}%)"
    else:
        est = f"BTC_LATERAL ({var_btc:+.2f}%)"

    with _CACHE_LOCK:
        _CACHE_BTC_1H[hora_key] = (var_btc, est)
    return var_btc, est

def _ms_a_hora_art_str(ms_val: int, incluir_fecha: bool = False) -> str:
    try:
        dt = datetime.fromtimestamp(int(ms_val) / 1000.0, tz=timezone.utc).astimezone(TZ_ART)
        return dt.strftime("%Y-%m-%d %H:%M") if incluir_fecha else dt.strftime("%H:%M")
    except Exception:
        return "-"

def _mediana_lista(vals: list, default: float = 0.0) -> float:
    clean = sorted([float(v) for v in vals if v is not None and not math.isnan(float(v))])
    if not clean:
        return default
    n = len(clean)
    mid = n // 2
    if n % 2 == 1:
        return round(clean[mid], 2)
    return round((clean[mid - 1] + clean[mid]) / 2.0, 2)

def _reconstruir_autopsia_24h_ganadora(
    session: requests.Session,
    symbol: str,
    base: str,
    p_ref: float,
    p_pico: float,
    fecha_evento: str = "",
    dt_art_actual: datetime = None,
    mem_60d: dict = None,
    historial_eventos_moneda: list = None,
    es_evento_hoy: bool = False,
) -> dict:
    """
    Motor forense completo (estilo pericia AT) para cada moneda >= +8% (hoy y noviembre/diciembre):
    1) Línea de tiempo intradía 5m/15m en ART (compresión previa, hora y precio base de ignición, pico, retención).
    2) Auditoría de Radar y Memoria 30-60d (ACTIVA / INVALIDADA_EN_PISO / FUERA, apariciones, caída desde techo, días en piso).
    3) Foto exacta T-1 / T0 (BB_Width_1H_T1, Spread_MA_15m_T1, RSI_1H_T1, Vol_5m_T0, Vol_15m_T0, Max_Drawdown_Post_T0_Pct).
    4) Calidad de explosión (Tiempo_Sobre_TP1_Min, SOSTENIDA vs MECHA_PUMP_DUMP), Barrida_Previa_Pct, BTC_Estado_En_T0 y Ola #2.
    5) Conclusión automática (Patron_Entrada_Detectado).
    """
    dt_now_art = dt_art_actual or ahora_art()
    fecha_ev = (fecha_evento or dt_now_art.strftime("%Y-%m-%d"))[:10]
    mem = mem_60d or {}

    out = {
        "ok": False,
        "fecha_evento": fecha_ev,
        "hora_inicio_compresion_art": "-",
        "horas_lateralizando": 0.0,
        "hora_ignicion_art": "-",
        "precio_base_ignicion": p_ref,
        "hora_pico_art": "-",
        "subida_desde_base_pct": 0.0,
        "horas_mantenida_subida": 0.0,
        "retencion_desde_pico_pct": 0.0,
        "tiempo_sobre_tp1_min": 0,
        "calidad_vela_explosion": "SIN_DATO",
        "barrida_previa_pct": 0.0,
        "var_btc_1h_t0": 0.0,
        "btc_estado_t0": "BTC_NEUTRO",
        "estado_radar_previo": "FUERA",
        "apariciones_60d": int(mem.get("apariciones_reg", 0)),
        "ganadoras_60d": 0,
        "caida_desde_techo_oct_nov_pct": 0.0,
        "dias_en_piso": 0,
        "dias_entre_explosiones": -1,
        "repitio_subida_7d": "NO",
        "bb_width_1h_t1": 0.0,
        "spread_ma_15m_t1": 0.0,
        "rsi_1h_t1": 50.0,
        "vol_5m_t0": 0.0,
        "vol_15m_t0": 0.0,
        "vol_1h_prev": 0.0,
        "max_drawdown_post_t0_pct": 0.0,
        "alineacion_5m_prev": 1,
        "ob_antes_txt": "N/A (HIST_BINANCE)" if not es_evento_hoy else "1.45x",
        "precio_ref_24h": p_ref,
        "precio_pico_24h": p_pico,
        "retorno_24h_real": 0.0,
        "toco_sl_antes": "NO",
        "estructura_1d": "Suelo / Base 1d",
        "patron_entrada_detectado": "P4: RUPTURA_INTRADIA_5M",
    }
    if not session:
        return out

    try:
        dt_ev_naive = datetime.strptime(fecha_ev, "%Y-%m-%d")
    except Exception:
        dt_ev_naive = datetime(dt_now_art.year, dt_now_art.month, dt_now_art.day)

    inicio_dia_ev_art = datetime(dt_ev_naive.year, dt_ev_naive.month, dt_ev_naive.day, 0, 0, tzinfo=TZ_ART)
    fin_dia_ev_art = inicio_dia_ev_art + timedelta(hours=24)
    if es_evento_hoy and dt_now_art < fin_dia_ev_art:
        fin_ventana_art = dt_now_art
    else:
        fin_ventana_art = fin_dia_ev_art

    ms_fin_ev = int(fin_ventana_art.astimezone(timezone.utc).timestamp() * 1000)
    ms_ini_ev = int(inicio_dia_ev_art.astimezone(timezone.utc).timestamp() * 1000)

    # 1) Velas 1d (60 días) + Velas 1h (72h previas hasta fin evento) para memoria de piso y caída desde techo Oct/Nov
    ms_60d = ms_fin_ev - 65 * 86400 * 1000
    k1d = _descargar_klines_paginados(session, symbol, "1d", ms_60d, ms_fin_ev, max_llamadas=1)
    ms_72h = ms_ini_ev - 48 * 3600 * 1000
    k1h = _descargar_klines_paginados(session, symbol, "1h", ms_72h, ms_fin_ev, max_llamadas=1)
    # 2) Ventana puntual de 48h en 5m alrededor de la fecha ganadora (576 velas = 1 sola llamada)
    ms_48h_5m = ms_fin_ev - 48 * 3600 * 1000
    k5 = _descargar_klines_paginados(session, symbol, "5m", ms_48h_5m, ms_fin_ev, max_llamadas=1)
    # 3) Ventana de 60h en 15m para spread MA7/25/99 en T-1 (240 velas = 1 llamada)
    ms_60h_15m = ms_fin_ev - 60 * 3600 * 1000
    k15 = _descargar_klines_paginados(session, symbol, "15m", ms_60h_15m, ms_fin_ev, max_llamadas=1)

    if len(k1h) < 22 or len(k5) < 60 or len(k15) < 40:
        return out

    # --- A. Memoria 30-60d desde velas 1d + historial de eventos ---
    techo_60d = max([float(x[2]) for x in k1d] + [p_pico, 0.0]) if k1d else p_pico
    piso_60d = min([float(x[3]) for x in k1d if float(x[3]) > 0] + ([p_ref] if p_ref > 0 else [1e9])) if k1d else p_ref
    dias_en_piso = 0
    if k1d and piso_60d > 0:
        umbral_piso = piso_60d * 1.18
        for x in reversed(k1d[:-1]):
            if float(x[4]) <= umbral_piso:
                dias_en_piso += 1
            else:
                break

    ev_list = sorted({str(d)[:10] for d in (historial_eventos_moneda or []) if str(d)[:10]})
    ev_previos = [d for d in ev_list if d < fecha_ev]
    ev_posteriores = [d for d in ev_list if d > fecha_ev]
    ganadoras_60d = len(ev_previos)
    dias_entre_explosiones = -1
    repitio_7d = "NO"
    if ev_previos:
        try:
            d_prev = datetime.strptime(ev_previos[-1], "%Y-%m-%d")
            dias_entre_explosiones = max(0, (dt_ev_naive - d_prev).days)
            if 1 <= dias_entre_explosiones <= 7:
                repitio_7d = "SI"
        except Exception:
            pass
    if ev_posteriores and repitio_7d == "NO":
        try:
            d_post = datetime.strptime(ev_posteriores[0], "%Y-%m-%d")
            if 1 <= (d_post - dt_ev_naive).days <= 7:
                repitio_7d = "SI"
        except Exception:
            pass

    # --- B. Reconstrucción intradía 5m del día ganador ---
    k5_dia = [x for x in k5 if int(x[0]) >= ms_ini_ev]
    if len(k5_dia) < 6:
        k5_dia = k5[-72:]

    vela_pico = max(k5_dia, key=lambda x: float(x[2]))
    idx_pico_5m = k5.index(vela_pico)
    p_pico_5m = max(float(vela_pico[2]), p_pico)
    ms_pico = int(vela_pico[0])

    # Buscar Punto Cero (T0): inicio de la compresión previa y primera vela de ignición 5m antes del pico
    lookback_start = max(12, idx_pico_5m - 96)  # hasta 8h antes del pico
    vols_5m_all = [float(x[5]) for x in k5]

    # Detectar caja de compresión previa al arranque (rango estrecho antes de T0)
    idx_t0 = max(lookback_start, idx_pico_5m - 12)
    for j in range(idx_pico_5m - 1, lookback_start, -1):
        sub_caja = k5[max(0, j - 18):j]
        if len(sub_caja) < 8:
            continue
        hi_c = max(float(v[2]) for v in sub_caja)
        lo_c = min(float(v[3]) for v in sub_caja)
        med_v = sorted([float(v[5]) for v in sub_caja])[len(sub_caja) // 2] or 1.0
        vol_j = float(k5[j][5])
        cierre_j = float(k5[j][4])
        aper_j = float(k5[j][1])
        rango_caja_pct = ((hi_c - lo_c) / lo_c * 100.0) if lo_c > 0 else 99.0
        if cierre_j > hi_c and cierre_j > aper_j and (vol_j / med_v) >= 2.0 and rango_caja_pct <= 6.5:
            idx_t0 = j
            break
    else:
        # Fallback: mínimo local previo al impulso donde arranca el tramo alcista
        tramo_pre = k5[lookback_start:idx_pico_5m + 1]
        if tramo_pre:
            v_min_pre = min(tramo_pre, key=lambda x: float(x[3]))
            idx_t0 = min(idx_pico_5m, k5.index(v_min_pre) + 1)

    vela_t0 = k5[idx_t0]
    ms_t0 = int(vela_t0[0])
    p_base_t0 = float(vela_t0[1]) if float(vela_t0[1]) > 0 else (p_ref or float(k5_dia[0][1]))
    if p_base_t0 <= 0:
        p_base_t0 = p_ref

    # Inicio de compresión previa a T0: retroceder mientras el precio se mantuvo dentro de +-3.2% del precio base T0
    idx_comp_ini = idx_t0
    for j in range(idx_t0 - 1, max(0, idx_t0 - 144), -1):
        c_j = float(k5[j][4])
        if p_base_t0 > 0 and abs((c_j - p_base_t0) / p_base_t0) <= 0.032:
            idx_comp_ini = j
        else:
            break
    ms_comp_ini = int(k5[idx_comp_ini][0])
    horas_lat = round(max(0.1, (ms_t0 - ms_comp_ini) / 3600000.0), 1)

    # Barrida previa (Stop-Hunt en las 2 horas = 24 velas de 5m antes de T0)
    pre_2h = k5[max(0, idx_t0 - 24):idx_t0]
    if pre_2h and p_base_t0 > 0:
        min_pre_2h = min(float(v[3]) for v in pre_2h)
        barrida_pct = round(min(0.0, ((min_pre_2h - p_base_t0) / p_base_t0) * 100.0), 2)
    else:
        barrida_pct = 0.0

    # --- C. Foto exacta T-1 y T0 (BB_Width_1H_T1, Spread_MA_15m_T1, RSI_1H_T1, Vol_5m_T0, Vol_15m_T0) ---
    # 1) 1h en T-1 (velas cerradas estrictamente antes de ms_t0)
    k1h_t1 = [x for x in k1h if int(x[6]) <= ms_t0]
    if len(k1h_t1) < 20:
        k1h_t1 = k1h[:max(20, len(k1h) - 2)]
    c1h_t1 = [float(x[4]) for x in k1h_t1]
    rsi_1h_t1 = calcular_rsi(c1h_t1, 14)
    sl_bb = c1h_t1[-20:]
    if sl_bb:
        sma_bb = sum(sl_bb) / len(sl_bb)
        std_bb = math.sqrt(sum((v - sma_bb) ** 2 for v in sl_bb) / len(sl_bb))
        bb_width_1h_t1 = round(((4.0 * std_bb) / sma_bb) * 100.0, 2) if sma_bb > 0 else 10.0
    else:
        bb_width_1h_t1 = 10.0

    v1h_rec = sum(float(x[7]) for x in k1h_t1[-2:]) / 2.0 if len(k1h_t1) >= 2 else 1.0
    v1h_prev = sum(float(x[7]) for x in k1h_t1[-12:-2]) / 10.0 if len(k1h_t1) >= 12 else v1h_rec
    vol_1h_prev = round(v1h_rec / v1h_prev, 2) if v1h_prev > 0 else 1.0

    # 2) 15m en T-1 (spread MA7/25/99 justo antes de T0) y T0 (Vol_15m_T0)
    k15_t1 = [x for x in k15 if int(x[6]) <= ms_t0]
    if len(k15_t1) >= 99:
        c15_t1 = [float(x[4]) for x in k15_t1]
        m7 = sum(c15_t1[-7:]) / 7.0
        m25 = sum(c15_t1[-25:]) / 25.0
        m99 = sum(c15_t1[-99:]) / 99.0
        spread_15m_t1 = round(((max(m7, m25, m99) - min(m7, m25, m99)) / m99) * 100.0, 2) if m99 > 0 else 9.99
    elif len(k15_t1) >= 25:
        c15_t1 = [float(x[4]) for x in k15_t1]
        m7 = sum(c15_t1[-7:]) / 7.0
        m25 = sum(c15_t1[-25:]) / 25.0
        spread_15m_t1 = round(abs(m7 - m25) / m25 * 100.0, 2) if m25 > 0 else 9.99
    else:
        spread_15m_t1 = 9.99

    k15_t0_list = [x for x in k15 if int(x[0]) <= ms_t0 <= int(x[6])]
    if k15_t0_list:
        v15_t0 = float(k15_t0_list[0][5])
        idx_15_t0 = k15.index(k15_t0_list[0])
        base_15 = vols_15_prev = [float(x[5]) for x in k15[max(0, idx_15_t0 - 10):idx_15_t0]]
        med_15 = (sum(vols_15_prev) / len(vols_15_prev)) if vols_15_prev else v15_t0
        vol_15m_t0 = round(v15_t0 / med_15, 2) if med_15 > 0 else 1.0
    else:
        vol_15m_t0 = 1.0

    # 3) Vol_5m_T0 y alineación 5m previa
    v5_t0 = float(vela_t0[5])
    prev_5_vols = vols_5m_all[max(0, idx_t0 - 12):idx_t0]
    med_v5_prev = (sum(prev_5_vols) / len(prev_5_vols)) if prev_5_vols else v5_t0
    vol_5m_t0 = round(v5_t0 / med_v5_prev, 2) if med_v5_prev > 0 else 1.0

    k5_slice_t1 = k5[max(0, idx_t0 - 105):idx_t0]
    if len(k5_slice_t1) >= 102 and len(k1h_t1) >= 20:
        al_5m_t1 = _calcular_alineacion_5m_desde_klines(k5_slice_t1, k1h_t1)
        alin_prev_score = al_5m_t1.get("alineacion_5m", 1)
    else:
        alin_prev_score = 1

    # --- D. Post-Ignición T0: Drawdown máximo, Retención, Tiempo sobre TP1 (+15.5%) y Calidad Vela ---
    post_t0_velas = k5[idx_t0:]
    min_post_t0 = min(float(x[3]) for x in post_t0_velas) if post_t0_velas else p_base_t0
    max_dd_post_t0 = round(min(0.0, ((min_post_t0 - p_base_t0) / p_base_t0) * 100.0), 2) if p_base_t0 > 0 else 0.0
    toco_sl = "SI" if max_dd_post_t0 <= -3.5 else "NO"

    p_cierre_dia = float(k5_dia[-1][4]) if k5_dia else p_pico_5m
    subida_desde_base = round(((p_pico_5m - p_base_t0) / p_base_t0) * 100.0, 2) if p_base_t0 > 0 else 0.0
    retencion_pico_pct = round(((p_cierre_dia - p_base_t0) / p_base_t0) * 100.0, 2) if p_base_t0 > 0 else 0.0

    # Tiempo sostenido arriba de +8% y arriba de TP1 (+15.5%)
    umbral_8_p = p_base_t0 * 1.08
    umbral_tp1_p = p_base_t0 * (1.0 + TP1_MEDIANA_ROJAS_PCT)
    velas_sobre_8 = sum(1 for x in post_t0_velas if float(x[4]) >= umbral_8_p)
    velas_sobre_tp1 = sum(1 for x in post_t0_velas if float(x[4]) >= umbral_tp1_p)
    horas_mantenida = round((velas_sobre_8 * 5.0) / 60.0, 1)
    tiempo_sobre_tp1_min = int(velas_sobre_tp1 * 5)

    # Calidad de vela en el pico (cuerpo vs mecha superior)
    o_pk, h_pk, l_pk, c_pk = float(vela_pico[1]), float(vela_pico[2]), float(vela_pico[3]), float(vela_pico[4])
    rango_pk = max(1e-12, h_pk - l_pk)
    mecha_sup_ratio = (h_pk - max(o_pk, c_pk)) / rango_pk
    if tiempo_sobre_tp1_min >= 20 or (retencion_pico_pct >= (subida_desde_base * 0.55) and mecha_sup_ratio < 0.55):
        calidad_vela = "SOSTENIDA"
    elif mecha_sup_ratio >= 0.65 and velas_sobre_tp1 <= 2:
        calidad_vela = "MECHA_PUMP_DUMP"
    else:
        calidad_vela = "IMPULSO_MODERADO"

    # Caída desde techo 60d (Oct/Nov) hasta base de ignición
    caida_techo_pct = round(((p_base_t0 - techo_60d) / techo_60d) * 100.0, 2) if (techo_60d > 0 and p_base_t0 > 0) else 0.0

    # Contexto BTC en T0
    var_btc_t0, btc_est_t0 = _obtener_contexto_btc_en_t0(session, ms_t0)

    # --- E. Estado en Radar Previo + Conclusión Automática (Patrón de Entrada Detectado) ---
    fue_inv = bool(mem.get("fue_invalidada") or mem.get("ult_invalidada"))
    en_rad = int(mem.get("apariciones_reg", 0)) > 0
    if fue_inv and dias_en_piso >= 2:
        estado_radar_prev = "INVALIDADA_EN_PISO"
    elif en_rad:
        estado_radar_prev = "ACTIVA"
    else:
        estado_radar_prev = "FUERA"

    # Clasificación automática forense
    if estado_radar_prev == "INVALIDADA_EN_PISO" or (caida_techo_pct <= -35.0 and dias_en_piso >= 3):
        patron_det = "P1: RESORTE_EN_PISO_INVALIDADO"
    elif repitio_7d == "SI" or ganadoras_60d >= 1:
        patron_det = "P2: CONTINUACION_OLA2"
    elif bb_width_1h_t1 <= 8.5 and spread_15m_t1 <= 2.20 and vol_5m_t0 >= 2.0:
        patron_det = "P3: REINCIDENTE_COMPRIMIDA_5M"
    elif var_btc_t0 <= -1.0:
        patron_det = "P4: EXPLOSION_CONTRA_BTC"
    elif barrida_pct <= -1.5:
        patron_det = "P5: BARRIDA_STOPS_Y_GIRO"
    else:
        patron_det = "P6: IGNICION_VOLUMEN_5M"

    out.update({
        "ok": True,
        "fecha_evento": fecha_ev,
        "hora_inicio_compresion_art": _ms_a_hora_art_str(ms_comp_ini, incluir_fecha=False),
        "horas_lateralizando": horas_lat,
        "hora_ignicion_art": _ms_a_hora_art_str(ms_t0, incluir_fecha=False),
        "precio_base_ignicion": round(p_base_t0, 8),
        "hora_pico_art": _ms_a_hora_art_str(ms_pico, incluir_fecha=False),
        "subida_desde_base_pct": subida_desde_base,
        "horas_mantenida_subida": horas_mantenida,
        "retencion_desde_pico_pct": retencion_pico_pct,
        "tiempo_sobre_tp1_min": tiempo_sobre_tp1_min,
        "calidad_vela_explosion": calidad_vela,
        "barrida_previa_pct": barrida_pct,
        "var_btc_1h_t0": var_btc_t0,
        "btc_estado_t0": btc_est_t0,
        "estado_radar_previo": estado_radar_prev,
        "apariciones_60d": int(mem.get("apariciones_reg", 0)),
        "ganadoras_60d": ganadoras_60d,
        "caida_desde_techo_oct_nov_pct": caida_techo_pct,
        "dias_en_piso": dias_en_piso,
        "dias_entre_explosiones": dias_entre_explosiones,
        "repitio_subida_7d": repitio_7d,
        "bb_width_1h_t1": bb_width_1h_t1,
        "spread_ma_15m_t1": spread_15m_t1,
        "rsi_1h_t1": rsi_1h_t1,
        "vol_5m_t0": vol_5m_t0,
        "vol_15m_t0": vol_15m_t0,
        "vol_1h_prev": vol_1h_prev,
        "max_drawdown_post_t0_pct": max_dd_post_t0,
        "alineacion_5m_prev": alin_prev_score,
        "precio_ref_24h": round(p_base_t0, 8),
        "precio_pico_24h": round(p_pico_5m, 8),
        "retorno_24h_real": subida_desde_base,
        "toco_sl_antes": toco_sl,
        "estructura_1d": f"Piso {dias_en_piso}d ({caida_techo_pct:+.1f}% vs techo)" if dias_en_piso > 0 else "Recuperación 1d",
        "patron_entrada_detectado": patron_det,
    })
    return out

def _ejecutar_doble_carril_5m_y_autopsia(ctx: dict, candidatos: list) -> None:
    excel_path = _asegurar_excel_pre_file()
    if not os.path.exists(excel_path):
        return

    session = ctx.get("session")
    mapa_mkt = ctx.get("mapa_mkt") or {}
    puente = ctx.get("puente_cazador") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    aud_roj = ctx.get("auditoria_rojas") or {}
    aud_ama = ctx.get("auditoria_amarillas") or {}
    mem_60d_map = ctx.get("memoria_radar_60d") or {}
    ganadoras_hist = ctx.get("ganadoras_hist") or []
    ganadoras_dia_unif = ctx.get("ganadoras_dia_unificadas") or []
    ts_now = str(ctx.get("ts_now") or ahora_art().strftime("%Y-%m-%d %H:%M"))
    fecha_hoy = str(ctx.get("fecha_hoy") or ahora_art().strftime("%Y-%m-%d"))
    dt_art = _extraer_dt_art(ctx)

    # ==========================================================================
    # CARRIL 2: ZOOM 5M SOBRE ROJAS COMPRIMIDAS Y APROBADAS EN SEGUIMIENTO
    # ==========================================================================
    rojas_carril2 = [
        c for c in (candidatos or [])
        if (c.get("etapa") == "ROJO" or c.get("seguimiento_obligatorio"))
        and c.get("etapa") != "INVESTIGACION_AMARILLA"
        and (not c.get("extendida_24h") or c.get("seguimiento_obligatorio"))
    ]
    rojas_carril2.sort(
        key=lambda x: (
            bool(x.get("seguimiento_obligatorio")),
            x.get("es_live_radar", False),
            x.get("gatillo_15m", False),
            x.get("checks_ok", 0),
            x.get("score_comb", 0.0),
        ),
        reverse=True,
    )
    rojas_carril2 = rojas_carril2[:20]

    eval_5m_map = {}
    if session and rojas_carril2:
        with ThreadPoolExecutor(max_workers=MAX_WORKERS_BINANCE) as ex:
            futs_5m = {
                ex.submit(_evaluar_pregatillo_5m, session, c["symbol"]): c["symbol"]
                for c in rojas_carril2
            }
            for fut in as_completed(futs_5m):
                sym_5 = futs_5m[fut]
                try:
                    eval_5m_map[sym_5] = fut.result()
                except Exception:
                    eval_5m_map[sym_5] = {"ok": False}

    filas_carril2 = []
    carril2_top_tg = []
    for c in rojas_carril2:
        sym = c["symbol"]
        m5 = eval_5m_map.get(sym) or {}
        alin_5m = _a_int_seguro(m5.get("alineacion_5m"), 0)
        vol_5m = _a_float_seguro(m5.get("vol_surge_5m"), 0.0)
        bb_1h = _a_float_seguro(m5.get("bb_width_1h_pct"), 10.0)
        taker_5m = _a_float_seguro(m5.get("taker_buy_5m_pct"), 50.0)
        ema_lbl = str(m5.get("ema_lbl_5m") or "PLANA")
        macd_lbl = str(m5.get("macd_lbl_5m") or "NEUTRO / BAJISTA")
        checks_15m = _a_int_seguro(c.get("checks_ok"), 0)

        if alin_5m >= 4 and checks_15m >= 5:
            estado_5m = "🚀 DISPARO 5M+15M CONFIRMADO (ENTRAR AHORA)"
        elif alin_5m >= 3 or (alin_5m >= 2 and c.get("gatillo_15m")):
            estado_5m = "⚡ PRE-GATILLO 5M ACTIVO (ANTICIPAR ANTES DE 15M)"
        elif bb_1h <= 8.5 and c.get("ob_ratio", 0.0) >= 1.43:
            estado_5m = "🔥 COMPRESIÓN MÁXIMA BB 1H (CARGANDO RESORTE)"
        else:
            estado_5m = "⏳ EN COMPRESIÓN 5M (ESPERAR CRUCE EMA/MACD)"

        filas_carril2.append({
            "rank": 0,
            "Moneda": c["base"],
            "Estado_PreGatillo_5M": estado_5m,
            "Alineacion_5M_Num": alin_5m,
            "Alineacion_5M": f"{alin_5m}/4",
            "EMA_5M": ema_lbl,
            "MACD_5M": macd_lbl,
            "Vol_Surge_5M": vol_5m,
            "Taker_Buy_5M_Pct": taker_5m,
            "BB_Width_1H_Pct": bb_1h,
            "Checks_15M": f"{checks_15m}/6",
            "OB_Ratio": c.get("ob_ratio", 0.0),
            "RSI_1H": c.get("rsi_1h", 50.0),
            "Precio_Actual": c.get("precio", 0.0),
            "Stop_Loss": round(c.get("sl_prec", 0.0), 8),
            "TP1_15_5": round(c.get("tp1_prec", 0.0), 8),
        })

    filas_carril2.sort(
        key=lambda x: (x["Alineacion_5M_Num"], x["Vol_Surge_5M"], -x["BB_Width_1H_Pct"], x["OB_Ratio"]),
        reverse=True,
    )
    for idx_2, item2 in enumerate(filas_carril2, start=1):
        item2["rank"] = idx_2
        if idx_2 <= 5:
            carril2_top_tg.append({
                "base": item2["Moneda"],
                "alin_txt": item2["Alineacion_5M"],
                "ema_lbl": item2["EMA_5M"],
                "macd_lbl": item2["MACD_5M"],
                "vol_5m": item2["Vol_Surge_5M"],
                "bb_1h": item2["BB_Width_1H_Pct"],
            })

    # ==========================================================================
    # CARRIL 1: AUTOPSIA FORENSE COMPLETA (HOY DESDE 00:00 ART + HISTÓRICO OCT/NOV/DIC)
    # ==========================================================================
    ganadoras_pool = []
    vistos_aut = set()

    # Agrupar fechas de todas las explosiones por moneda para calcular Ola #2 / repeticiones
    fechas_por_moneda = {}
    for g in ganadoras_dia_unif:
        b = str(g.get("Moneda") or "").strip().upper()
        f = str(g.get("Fecha") or fecha_hoy)[:10]
        if b:
            fechas_por_moneda.setdefault(b, set()).add(f)
    for g in ganadoras_hist:
        b = str(g.get("Moneda") or "").strip().upper()
        f = str(g.get("Fecha Ganadora") or g.get("Fecha Verde") or "")[:10]
        if b and f:
            fechas_por_moneda.setdefault(b, set()).add(f)

    # 1) Prioridad absoluta: Ganadoras reales de HOY (desde 00:00 ART >= +8%)
    for g_hoy in ganadoras_dia_unif:
        base_g = str(g_hoy.get("Moneda") or "").strip().upper()
        sym_g, _ = _normalizar_sym_base(base_g)
        if not sym_g or (sym_g, fecha_hoy) in vistos_aut:
            continue
        vistos_aut.add((sym_g, fecha_hoy))
        p_ent = _a_float_seguro(g_hoy.get("Precio_Inicio_00h"), 0.0)
        p_act = _a_float_seguro(g_hoy.get("Precio_Actual"), 0.0) or float(mapa_mkt.get(sym_g, {}).get("precio_f", 0.0))
        max_s = _a_float_seguro(g_hoy.get("Max_Subida_Hoy_Pct"), 0.0)
        ganadoras_pool.append({
            "sym": sym_g,
            "base": base_g,
            "fecha_ev": fecha_hoy,
            "p_ent": p_ent,
            "p_act": p_act,
            "max_s": max_s,
            "es_hoy": True,
            "fuente": str(g_hoy.get("Fuente") or "BINANCE_00H_ART"),
        })

    # 2) Histórico consolidado (noviembre/diciembre >= +8%)
    for g in ganadoras_hist:
        max_s = _a_float_seguro(g.get("Max Subida %"), 0.0)
        if max_s < UMBRAL_GANADORA_PCT:
            continue
        base_g = str(g.get("Moneda") or "").strip().upper()
        sym_g, _ = _normalizar_sym_base(base_g)
        f_ev = str(g.get("Fecha Ganadora") or g.get("Fecha Verde") or fecha_hoy)[:10]
        if not sym_g or (sym_g, f_ev) in vistos_aut:
            continue
        vistos_aut.add((sym_g, f_ev))
        p_ent = _a_float_seguro(g.get("Precio Entrada"), 0.0)
        p_act = _a_float_seguro(g.get("Precio Actual"), 0.0) or float(mapa_mkt.get(sym_g, {}).get("precio_f", 0.0))
        ganadoras_pool.append({
            "sym": sym_g,
            "base": base_g,
            "fecha_ev": f_ev,
            "p_ent": p_ent,
            "p_act": p_act,
            "max_s": max_s,
            "es_hoy": (f_ev == fecha_hoy),
            "fuente": str(g.get("Fuente") or "HISTORICO"),
        })

    ganadoras_pool = ganadoras_pool[:35]

    autopsia_24h_map = {}
    if session and ganadoras_pool:
        with ThreadPoolExecutor(max_workers=MAX_WORKERS_BINANCE) as ex:
            futs_aut = {
                ex.submit(
                    _reconstruir_autopsia_24h_ganadora,
                    session,
                    it["sym"],
                    it["base"],
                    it["p_ent"],
                    it["p_act"],
                    it["fecha_ev"],
                    dt_art,
                    mem_60d_map.get(it["sym"], {}),
                    sorted(fechas_por_moneda.get(it["base"], [])),
                    it["es_hoy"],
                ): (it["sym"], it["fecha_ev"])
                for it in ganadoras_pool
            }
            for fut in as_completed(futs_aut):
                key_a = futs_aut[fut]
                try:
                    autopsia_24h_map[key_a] = fut.result()
                except Exception:
                    autopsia_24h_map[key_a] = {"ok": False}

    filas_carril1 = []
    for it in ganadoras_pool:
        sym = it["sym"]
        base = it["base"]
        f_ev = it["fecha_ev"]
        p_caz = puente.get(sym, {})
        r_reg = reg.get(sym, {})
        info_r = aud_roj.get(sym, {})
        info_a = aud_ama.get(sym, {})
        rec = autopsia_24h_map.get((sym, f_ev)) or {}

        en_caz = bool(p_caz or r_reg or info_r or info_a)
        en_pre = bool(r_reg or sym in puente)
        if r_reg.get("seguimiento_obligatorio_aprobada") or r_reg.get("via_rapida_verde"):
            donde_estaba = "APROBADA_EN_SEGUIMIENTO"
        elif sym in puente or sym in aud_roj or sym in aud_ama:
            donde_estaba = "CAPTURADA_EN_TOP"
        elif en_caz:
            donde_estaba = "CAZADOR_SIN_ESCALAR"
        else:
            donde_estaba = "FUERA_DE_RADAR"

        ruta_hist = (
            info_r.get("Secuencia_Etapas")
            or info_a.get("Secuencia_Etapas")
            or ("VERDE -> ROJO" if r_reg.get("fecha_verde") and str(r_reg.get("color_actual")).upper() == "ROJO" else ("VERDE" if r_reg.get("fecha_verde") else "SIN_ALERTA_PREVIA"))
        )

        # OB real solo si existió snapshot vivo; si es evento histórico sin snapshot, explícito N/A (HIST_BINANCE)
        snaps = r_reg.get("snapshots_entrada_roja") or []
        if snaps and _a_float_seguro(snaps[0].get("ob_ratio"), 0.0) > 0:
            ob_antes_val = f"{_a_float_seguro(snaps[0].get('ob_ratio'), 0.0):.2f}x"
        elif _a_float_seguro(p_caz.get("ob_ratio_e1"), 0.0) > 0 and it["es_hoy"]:
            ob_antes_val = f"{_a_float_seguro(p_caz.get('ob_ratio_e1'), 0.0):.2f}x"
        else:
            ob_antes_val = "N/A (HIST_BINANCE)"

        ret_real = max(it["max_s"], _a_float_seguro(rec.get("subida_desde_base_pct"), 0.0))
        estado_rad_prev = str(rec.get("estado_radar_previo") or ("ACTIVA" if en_caz else "FUERA"))

        filas_carril1.append({
            "Fecha_Evento": f_ev,
            "Moneda": base,
            "Donde_Estaba": donde_estaba,
            "Estado_Radar_Previo": estado_rad_prev,
            "Patron_Entrada_Detectado": str(rec.get("patron_entrada_detectado") or "P6: IGNICION_VOLUMEN_5M"),
            "Ruta_Historica": ruta_hist,
            "En_Cazador": "SÍ" if en_caz else "NO",
            "En_Pre_Explosion": "SÍ" if en_pre else "NO",
            "Hora_Inicio_Compresion_ART": str(rec.get("hora_inicio_compresion_art") or "-"),
            "Horas_Lateralizando": _a_float_seguro(rec.get("horas_lateralizando"), 0.0),
            "Hora_Ignicion_ART": str(rec.get("hora_ignicion_art") or "-"),
            "Precio_Base_Ignicion": _a_float_seguro(rec.get("precio_base_ignicion"), it["p_ent"]),
            "Hora_Pico_ART": str(rec.get("hora_pico_art") or "-"),
            "Precio_Pico_24h": _a_float_seguro(rec.get("precio_pico_24h"), it["p_act"]),
            "Retorno_24h_Real": round(ret_real, 2),
            "Subida_Desde_Base_Pct": _a_float_seguro(rec.get("subida_desde_base_pct"), round(ret_real, 2)),
            "Horas_Mantenida_Subida": _a_float_seguro(rec.get("horas_mantenida_subida"), 0.0),
            "Retencion_Desde_Pico_Pct": _a_float_seguro(rec.get("retencion_desde_pico_pct"), 0.0),
            "Tiempo_Sobre_TP1_Min": _a_int_seguro(rec.get("tiempo_sobre_tp1_min"), 0),
            "Calidad_Vela_Explosion": str(rec.get("calidad_vela_explosion") or "SIN_DATO"),
            "Barrida_Previa_Pct": _a_float_seguro(rec.get("barrida_previa_pct"), 0.0),
            "Max_Drawdown_Post_T0_Pct": _a_float_seguro(rec.get("max_drawdown_post_t0_pct"), 0.0),
            "Toco_SL_Antes_3_5": str(rec.get("toco_sl_antes") or "NO"),
            "BB_Width_1H_T1": _a_float_seguro(rec.get("bb_width_1h_t1"), 0.0),
            "Spread_MA_15m_T1": _a_float_seguro(rec.get("spread_ma_15m_t1"), 0.0),
            "RSI_1H_T1": _a_float_seguro(rec.get("rsi_1h_t1"), 50.0),
            "Vol_5m_T0": _a_float_seguro(rec.get("vol_5m_t0"), 0.0),
            "Vol_15m_T0": _a_float_seguro(rec.get("vol_15m_t0"), 0.0),
            "Vol_1h_Prev": _a_float_seguro(rec.get("vol_1h_prev"), 0.0),
            "Alineacion_5m_Prev": f"{_a_int_seguro(rec.get('alineacion_5m_prev'), 1)}/4",
            "OB_Antes": ob_antes_val,
            "Var_BTC_1h_En_T0": _a_float_seguro(rec.get("var_btc_1h_t0"), 0.0),
            "BTC_Estado_En_T0": str(rec.get("btc_estado_t0") or "BTC_NEUTRO"),
            "Apariciones_60d": _a_int_seguro(rec.get("apariciones_60d"), 0),
            "Ganadoras_60d": _a_int_seguro(rec.get("ganadoras_60d"), 0),
            "Caida_Desde_Techo_Oct_Nov_Pct": _a_float_seguro(rec.get("caida_desde_techo_oct_nov_pct"), 0.0),
            "Dias_En_Piso": _a_int_seguro(rec.get("dias_en_piso"), 0),
            "Dias_Entre_Explosiones": _a_int_seguro(rec.get("dias_entre_explosiones"), -1),
            "Repitio_Subida_7d": str(rec.get("repitio_subida_7d") or "NO"),
            "Estructura_1d_Antes": str(rec.get("estructura_1d") or "Suelo / Base 1d"),
        })

    filas_carril1.sort(key=lambda x: (x["Fecha_Evento"] == fecha_hoy, x["Fecha_Evento"], x["Retorno_24h_Real"]), reverse=True)

    # ==========================================================================
    # CALIBRACIÓN DINÁMICA DE UMBRALES 5M (HOJA 19)
    # ==========================================================================
    n_aut = max(1, len(filas_carril1))
    con_5m_prev = sum(1 for x in filas_carril1 if _a_int_seguro(str(x["Alineacion_5m_Prev"]).split("/")[0], 0) >= 2)
    con_vol5_alto = sum(1 for x in filas_carril1 if x["Vol_5m_T0"] >= 1.8)
    con_bb_estrecha = sum(1 for x in filas_carril1 if 0 < x["BB_Width_1H_T1"] <= 9.0)
    sin_tocar_sl = sum(1 for x in filas_carril1 if x["Toco_SL_Antes_3_5"] == "NO")

    try:
        wb = openpyxl.load_workbook(excel_path)

        # --- ESCRIBIR HOJA 17: CARRIL 2 ---
        if HOJA_CARRIL2_5M in wb.sheetnames:
            del wb[HOJA_CARRIL2_5M]
        ws17 = wb.create_sheet(title=HOJA_CARRIL2_5M)
        ws17["A1"] = f"CARRIL 2: PRE-GATILLO 5M (FUTURO INMEDIATO SOBRE ROJAS Y APROBADAS) — {ts_now} ART"
        ws17["A2"] = "Detecta aceleración temprana en velas de 5m (EMA 7>25>99 + MACD 5m + Vol 5m >=1.5x + Compresión BB 1h) antes de que cierre la vela de 15m."

        h17 = [
            "Rank", "Moneda", "Estado_PreGatillo_5M", "Alineacion_5M", "EMA_5M",
            "MACD_5M", "Vol_Surge_5M", "Taker_Buy_5M_%", "BB_Width_1H_%",
            "Checks_15M", "OB_Ratio", "RSI_1H", "Precio_Actual", "Stop_Loss", "TP1_15.5%"
        ]
        for c_i, h in enumerate(h17, start=1):
            ws17.cell(4, c_i, h)

        for idx_r, item in enumerate(filas_carril2, start=5):
            vals17 = [
                item["rank"], item["Moneda"], item["Estado_PreGatillo_5M"], item["Alineacion_5M"],
                item["EMA_5M"], item["MACD_5M"], item["Vol_Surge_5M"], item["Taker_Buy_5M_Pct"],
                item["BB_Width_1H_Pct"], item["Checks_15M"], item["OB_Ratio"], item["RSI_1H"],
                item["Precio_Actual"], item["Stop_Loss"], item["TP1_15_5"],
            ]
            for c_i, v in enumerate(vals17, start=1):
                ws17.cell(idx_r, c_i, _valor_celda_seguro(v))

        # --- ESCRIBIR HOJA 18: CARRIL 1 (AUTOPSIA FORENSE COMPLETA + VEREDICTO DEL PATRÓN) ---
        if HOJA_CARRIL1_AUTOPSIA in wb.sheetnames:
            del wb[HOJA_CARRIL1_AUTOPSIA]
        ws18 = wb.create_sheet(title=HOJA_CARRIL1_AUTOPSIA)
        ws18["A1"] = f"CARRIL 1: AUTOPSIA FORENSE DE GANADORAS (>= +8% HOY 00H ART E HISTÓRICO) — {ts_now} ART"
        ws18["A2"] = "Pericia completa 5m/15m/1h/1d: punto cero de ignición (ART), duración de compresión, memoria 60d (invalidadas en piso), barrida de stops, contexto BTC y calidad de vela."

        h18 = [
            "Fecha_Evento", "Moneda", "Donde_Estaba", "Estado_Radar_Previo", "Patron_Entrada_Detectado",
            "Ruta_Historica", "En_Cazador", "En_Pre_Explosion",
            "Hora_Inicio_Compresion_ART", "Horas_Lateralizando", "Hora_Ignicion_ART",
            "Precio_Base_Ignicion", "Hora_Pico_ART", "Precio_Pico_24h",
            "Retorno_24h_Real_%", "Subida_Desde_Base_%", "Horas_Mantenida_Subida",
            "Retencion_Desde_Pico_%", "Tiempo_Sobre_TP1_Min", "Calidad_Vela_Explosion",
            "Barrida_Previa_%", "Max_Drawdown_Post_T0_%", "Toco_SL_Antes_-3.5%",
            "BB_Width_1H_T1_%", "Spread_MA_15m_T1_%", "RSI_1H_T1",
            "Vol_5m_T0", "Vol_15m_T0", "Vol_1h_Prev", "Alineacion_5m_Prev",
            "OB_Antes", "Var_BTC_1h_En_T0_%", "BTC_Estado_En_T0",
            "Apariciones_60d", "Ganadoras_60d", "Caida_Desde_Techo_Oct_Nov_%",
            "Dias_En_Piso", "Dias_Entre_Explosiones", "Repitio_Subida_7d",
            "Estructura_1d_Antes"
        ]
        for c_i, h in enumerate(h18, start=1):
            ws18.cell(4, c_i, h)

        for idx_r, item in enumerate(filas_carril1, start=5):
            vals18 = [
                item["Fecha_Evento"], item["Moneda"], item["Donde_Estaba"], item["Estado_Radar_Previo"],
                item["Patron_Entrada_Detectado"], item["Ruta_Historica"], item["En_Cazador"],
                item["En_Pre_Explosion"], item["Hora_Inicio_Compresion_ART"], item["Horas_Lateralizando"],
                item["Hora_Ignicion_ART"], item["Precio_Base_Ignicion"], item["Hora_Pico_ART"],
                item["Precio_Pico_24h"], item["Retorno_24h_Real"], item["Subida_Desde_Base_Pct"],
                item["Horas_Mantenida_Subida"], item["Retencion_Desde_Pico_Pct"],
                item["Tiempo_Sobre_TP1_Min"], item["Calidad_Vela_Explosion"],
                item["Barrida_Previa_Pct"], item["Max_Drawdown_Post_T0_Pct"], item["Toco_SL_Antes_3_5"],
                item["BB_Width_1H_T1"], item["Spread_MA_15m_T1"], item["RSI_1H_T1"],
                item["Vol_5m_T0"], item["Vol_15m_T0"], item["Vol_1h_Prev"], item["Alineacion_5m_Prev"],
                item["OB_Antes"], item["Var_BTC_1h_En_T0"], item["BTC_Estado_En_T0"],
                item["Apariciones_60d"], item["Ganadoras_60d"], item["Caida_Desde_Techo_Oct_Nov_Pct"],
                item["Dias_En_Piso"], item["Dias_Entre_Explosiones"], item["Repitio_Subida_7d"],
                item["Estructura_1d_Antes"],
            ]
            for c_i, v in enumerate(vals18, start=1):
                ws18.cell(idx_r, c_i, _valor_celda_seguro(v))

        # --- TABLA FINAL: VEREDICTO DEL PATRÓN (FRECUENCIA, MEDIANA RETORNO, SL ÓPTIMO Y HORARIO ESTRELLA) ---
        fila_veredicto = 5 + len(filas_carril1) + 2
        ws18.cell(fila_veredicto, 1, "VEREDICTO DEL PATRÓN — SÍNTESIS ESTADÍSTICA PARA REGLAS AUTOMÁTICAS")
        h_verd = [
            "Patron_Entrada_Detectado",
            "Eventos_Detectados",
            "Frecuencia_%",
            "Retorno_Mediano_Post_Ignicion_%",
            "Drawdown_Mediano_Post_Entrada_%",
            "SL_Optimo_Sugerido_%",
            "Pct_Sostenidas_TP1",
            "Horario_Estrella_ART",
            "Regla_Accionable_Derivada",
        ]
        for c_i, h in enumerate(h_verd, start=1):
            ws18.cell(fila_veredicto + 1, c_i, h)

        grupos_pat = {}
        for x in filas_carril1:
            p_key = x["Patron_Entrada_Detectado"]
            grupos_pat.setdefault(p_key, []).append(x)

        tot_ev = max(1, len(filas_carril1))
        reglas_map = {
            "P1: RESORTE_EN_PISO_INVALIDADO": "No purgar monedas con caída >35% desde techo Oct/Nov y >=2d en piso; reactivar vigilancia 5m.",
            "P2: CONTINUACION_OLA2": "Mantener seguimiento activo 7 días tras 1ra explosión >=+8% para capturar Ola #2.",
            "P3: REINCIDENTE_COMPRIMIDA_5M": "Disparar pre-alerta temprana cuando BB_Width_1H <=8.5% + Spread_15m <=2.2% + Vol_5m >=2.0x.",
            "P4: EXPLOSION_CONTRA_BTC": "Habilitar entradas independientes cuando Vol_5m >=2.0x aunque BTC caiga <=-1.0%.",
            "P5: BARRIDA_STOPS_Y_GIRO": "Colocar 2do tramo Limit en -1.8%/-2.5% para absorber mecha de barrida previa a T0.",
            "P6: IGNICION_VOLUMEN_5M": "Confirmar ruptura con cierre 5m sobre caja previa y retención >=20 min sobre TP1.",
        }

        orden_veredicto = sorted(grupos_pat.items(), key=lambda kv: len(kv[1]), reverse=True)
        for idx_v, (pat_name, g_items) in enumerate(orden_veredicto, start=fila_veredicto + 2):
            cnt_p = len(g_items)
            freq_p = round((cnt_p / tot_ev) * 100.0, 1)
            med_ret = _mediana_lista([x["Subida_Desde_Base_Pct"] for x in g_items], 0.0)
            med_dd = _mediana_lista([x["Max_Drawdown_Post_T0_Pct"] for x in g_items], -2.0)
            sl_opt = round(min(-2.5, med_dd - 0.8), 1)
            sost_cnt = sum(1 for x in g_items if x["Calidad_Vela_Explosion"] == "SOSTENIDA")
            pct_sost = round((sost_cnt / cnt_p) * 100.0, 1) if cnt_p > 0 else 0.0

            # Horario estrella (franja horaria ART con más igniciones T0)
            horas_t0 = [str(x["Hora_Ignicion_ART"])[:2] for x in g_items if len(str(x["Hora_Ignicion_ART"])) >= 2 and str(x["Hora_Ignicion_ART"])[:2].isdigit()]
            if horas_t0:
                franja_top = max(set(horas_t0), key=horas_t0.count)
                cnt_f = horas_t0.count(franja_top)
                horario_est = f"{franja_top}:00-{franja_top}:59 ART ({cnt_f}/{cnt_p})"
            else:
                horario_est = "Sin dato horario"

            fila_v = [
                pat_name,
                cnt_p,
                freq_p,
                med_ret,
                med_dd,
                sl_opt,
                pct_sost,
                horario_est,
                reglas_map.get(pat_name, "Monitorear confluencia 5m + 15m."),
            ]
            for c_i, val_v in enumerate(fila_v, start=1):
                ws18.cell(idx_v, c_i, _valor_celda_seguro(val_v))

        # --- ESCRIBIR HOJA 19: CALIBRACIÓN PATRÓN 5M ---
        if HOJA_CALIBRACION_5M in wb.sheetnames:
            del wb[HOJA_CALIBRACION_5M]
        ws19 = wb.create_sheet(title=HOJA_CALIBRACION_5M)
        ws19["A1"] = f"CALIBRACIÓN Y RETROALIMENTACIÓN: AUTOPSIA GANADORAS -> REGLA 5M ({ts_now} ART)"
        ws19["A2"] = "Compara lo que hicieron las ganadoras reales de hoy y las históricas justo antes de explotar vs el filtro actual del Carril 2 (5m)."

        h19 = ["Indicador / Filtro 5M", "Cumplen en Ganadoras", "% en Ganadoras", "Umbral Calibrado Carril 2", "Acción de Retroalimentación"]
        for c_i, h in enumerate(h19, start=1):
            ws19.cell(4, c_i, h)

        cal_rows = [
            ("1. Alineación temprana 5m (>= 2/4 antes del pico)", f"{con_5m_prev}/{len(filas_carril1)}", f"{round((con_5m_prev / n_aut) * 100.0, 1)}%", ">= 2/4 (Pre-Gatillo) | 4/4 (Disparo)", "Mantener alerta anticipada en 5m antes de esperar cierre 15m"),
            ("2. Explosión de volumen 5m en ignición T0 (>= 1.8x)", f"{con_vol5_alto}/{len(filas_carril1)}", f"{round((con_vol5_alto / n_aut) * 100.0, 1)}%", "Vol_Surge_5M >= 1.50x", "Priorizar rojas cuyo volumen 5m supere 1.5x el promedio de 5 velas"),
            ("3. Compresión Bollinger 1H previa (<= 9.0%)", f"{con_bb_estrecha}/{len(filas_carril1)}", f"{round((con_bb_estrecha / n_aut) * 100.0, 1)}%", "BB_Width_1H <= 8.5%", "Detectar estrangulamiento de volatilidad antes de expansión"),
            ("4. Supervivencia sin tocar SL -3.5% antes del TP1", f"{sin_tocar_sl}/{len(filas_carril1)}", f"{round((sin_tocar_sl / n_aut) * 100.0, 1)}%", "SL dinámico -3.5% a -6.5%", "Evitar entradas si RSI 1h > 68 o sin soporte OB >= 1.43x"),
            ("5. Capturadas previamente en Radar (E1 o E2)", f"{sum(1 for x in filas_carril1 if x['En_Cazador'] == 'SÍ')}/{len(filas_carril1)}", f"{round((sum(1 for x in filas_carril1 if x['En_Cazador'] == 'SÍ') / n_aut) * 100.0, 1)}%", "Sincronía Espejo E1 + Centinela", "Mantener seguimiento obligatorio en aprobadas e invalidadas en piso"),
        ]
        for idx_c, r_cal in enumerate(cal_rows, start=5):
            for c_i, val_c in enumerate(r_cal, start=1):
                ws19.cell(idx_c, c_i, _valor_celda_seguro(val_c))

        if "AUDIT_DIAGNOSTICO" in wb.sheetnames:
            ws_d = wb["AUDIT_DIAGNOSTICO"]
            existentes_d = {ws_d.cell(r, 1).value: r for r in range(3, ws_d.max_row + 1)}
            nuevas_d = [
                (HOJA_CARRIL2_5M, f"OK — {len(filas_carril2)} rojas/aprobadas en zoom 5m"),
                (HOJA_CARRIL1_AUTOPSIA, f"OK — {len(filas_carril1)} autopsias ({len(ganadoras_dia_unif)} hoy 00h ART) + {len(orden_veredicto)} patrones veredicto"),
                (HOJA_CALIBRACION_5M, "OK — Calibración automática activa"),
            ]
            next_r = ws_d.max_row + 1
            for h_nom, est_txt in nuevas_d:
                rr = existentes_d.get(h_nom, next_r)
                if rr == next_r:
                    next_r += 1
                ws_d.cell(rr, 1, h_nom)
                ws_d.cell(rr, 2, wb[h_nom].max_row)
                ws_d.cell(rr, 3, wb[h_nom].max_column)
                ws_d.cell(rr, 4, est_txt)

        _guardar_workbook_atomico(wb, excel_path)

        ctx["resumen_doble_carril"] = {
            "carril2_evaluadas": len(filas_carril2),
            "carril2_top": carril2_top_tg,
            "carril1_autopsias": len(filas_carril1),
            "carril1_top": [
                {
                    "base": x["Moneda"],
                    "ret_real": x["Retorno_24h_Real"],
                    "donde": x["Donde_Estaba"],
                    "patron_detectado": x["Patron_Entrada_Detectado"],
                    "hora_ignicion_art": x["Hora_Ignicion_ART"],
                    "ruta": x["Ruta_Historica"],
                    "v5m": x["Vol_5m_T0"],
                }
                for x in filas_carril1[:5]
            ],
        }
        log.info(
            f"Doble Carril 5M + Autopsia Forense ({VERSION_TAG}) sincronizado: "
            f"Carril 2={len(filas_carril2)} | Carril 1={len(filas_carril1)} autopsias ({len(ganadoras_dia_unif)} hoy 00h ART) | Veredictos={len(orden_veredicto)}."
        )
    except Exception as e:
        log.warning(f"No se pudo escribir Doble Carril 5M en {excel_path}: {e}")

# ==============================================================================
# 8. ORQUESTADOR PRINCIPAL
# ==============================================================================
def main() -> None:
    dt_inicio = ahora_art()
    log.info(f"=== INICIANDO BOT PRE-EXPLOSIÓN {VERSION_TAG} ({dt_inicio.strftime('%Y-%m-%d %H:%M')} ART) ===")

    ctx = {"dt_art": dt_inicio}
    ctx = paso_1_hidratar_registro(ctx)
    ctx = paso_2_obtener_mercado(ctx)

    if not ctx.get("mercado_ok"):
        log.error("No se pudieron obtener cotizaciones vivas de Binance. Abortando corrida.")
        return

    candidatos = _evaluar_candidatos_tecnicos(ctx)
    _actualizar_excel_sincronizado(ctx, candidatos)
    _ejecutar_doble_carril_5m_y_autopsia(ctx, candidatos)
    _guardar_reporte_json(ctx, candidatos)
    enviar_reporte_telegram(ctx, candidatos)

    log.info(f"=== CORRIDA {VERSION_TAG} COMPLETADA EXITOSAMENTE ({len(candidatos)} candidatos evaluados) ===")

if __name__ == "__main__":
    main()
