#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
central_cripto_total.py
Pipeline unificado en cadena:
- Lee el mercado Spot y Futuros de Binance.
- Analiza ganadoras, acumulación 24h, acumulación silenciosa (IA) y favoritas.
- Extrae y clasifica MONEDAS PERDEDORAS (Caída Libre vs. Zona de Piso/Rebote vs. Retroceso Contenido)
  para evitar repetir siempre lo mismo y filtrar cebos / caídas peligrosas.
- Cruza las perdedoras y los candidatos con la posta de colores, recurrencia histórica y confluencia.
- Consolida historial, ejecuta Asistente IA, genera el Excel táctico y envía los reportes a Telegram.
"""

import os
import re
import sys
import json
import time
import random
import html
import copy
import shutil
import logging
import subprocess
from collections import Counter
from datetime import datetime, date, timezone, timedelta

# ==============================================================================
# AUTO-INSTALACIÓN BLINDADA DE DEPENDENCIAS
# ==============================================================================
for mod, pkg in [
    ("requests", "requests"),
    ("matplotlib", "matplotlib"),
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
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    from google import genai
except Exception:
    genai = None

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("central_cripto_total")

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL Y VARIABLES DE ENTORNO
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (
    os.getenv("TOPIC_ID_TACTICO")
    or os.getenv("TOPIC_ID_CENTRAL")
    or "4"
).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()
BASE_URL_NETLIFY = "https://gregarious-frangollo-0346c5.netlify.app"

PRECIO_MAX_SILENCIOSA = 5.00
ARCHIVO_MEMORIA_PERLAS = "ultimas_perlas.json"
HISTORIAL_FILE = "historial_perlas.json"
HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
MAESTRO_BASE_FILE = "CAZADOR_TACTICO_MAESTRO_UNIFICADO.xlsx"
PRECISION_V3_FILE = "CAZADOR_TACTICO_PRECISION_V3.xlsx"
EXCEL_TACTICO_FILE = "HISTORICO_CAZADOR_TACTICO.xlsx"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]
MAX_BACKFILL_KLINES_POR_CICLO = 30

BENCHMARK_CONVERSION = {
    "RECURRENCIA_3_MAS_ESCALADA": 69.8,
    "ESCALADA_COLOR_SI": 67.2,
    "CONFLUENCIA_CAZADOR_PRE": 65.5,
    "SOLO_PRE_EXPLOSION": 47.3,
    "VERDE_INICIAL_TODAS": 43.2,
    "SIN_ESCALADA_NO": 20.6,
    "APARICION_SOLA_1": 6.5,
}

LEYES_CONFIG = {
    "CAIDA_24H_MAX_PCT": -4.0,
    "DD_MAX_VERDE_PCT": -3.5,
    "DD_INVALIDACION_PCT": -7.0,
    "SUBIDA_MIN_LATERAL_PCT": 4.0,
    "RECURRENCIA_MIN_PASE": 3,
    "DIST_MIN_1D_MIN_PCT": 2.0,
    "POS_RANGO_1D_MAX_VERDE": 65.0,
    "POS_RANGO_MIN_ROJO": 45.0,
    "POS_RANGO_MAX_ROJO": 88.0,
    "TOP_IA_PRESELECCION": 10,
    "TOP_FINAL_VERDE": 5,
    "CUPO_MAX_MODO2": 3,
    "VENTANA_VERDE_MAX_DIAS": 20,
    "VENTANA_AMARILLO_RECIENTE_DIAS": 4,
}

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "BUSD", "AEUR", "EURI",
    "USD1", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "PAXG", "XAUT", "U", "USDG",
    "USDS", "PYUSD", "GUSD", "SUSD", "FRAX", "CREAM", "EPX", "FOR", "VGX", "WNXM",
    "BOND", "LOOM", "OAX", "MULTI", "KP3R", "AKRO", "BLZ", "WRX", "SNXXB", "MSTRB",
    "GBP", "TRY", "BRL", "ARS",
}

EXCL_RADAR = EXCL_BASE | {
    "BTC", "ETH", "SOL", "ADA", "XRP", "DOGE", "TRX", "SHIB", "AVAX", "LINK", "BNB",
    "DOT", "NEAR", "SUI", "PEPE", "UNI", "HBAR", "FIL", "XLM", "ATOM", "ICP", "AAVE",
    "LTC", "BCH", "ETC", "APT", "ARB", "OP", "INJ", "RENDER", "TON", "SEI", "TIA",
    "STX", "IMX", "VET", "ALGO", "GRT", "THETA", "FTM", "RUNE", "MKR", "LDO", "QNT",
    "KAS", "TAO", "FET", "WIF", "BONK", "FLOKI", "ENA", "WLD", "ONDO", "JUP", "PYTH",
    "STRK", "ZK", "EIGEN",
}

FAVORITAS_BASE = ["QI", "TUT", "NEIRO", "LUNC", "BANK"]
_CACHE_TECNICO_CICLO = {}


# ==============================================================================
# 2. UTILIDADES DE TIEMPO, PARSEO Y FORMATO
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def _parsear_fecha_excel(val) -> date:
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


# ==============================================================================
# 3. PERSISTENCIA DE MEMORIA Y CONFLUENCIA
# ==============================================================================
def cargar_memoria_perlas() -> list:
    if os.path.exists(ARCHIVO_MEMORIA_PERLAS):
        try:
            with open(ARCHIVO_MEMORIA_PERLAS, "r", encoding="utf-8") as f:
                data = json.load(f)
            return data if isinstance(data, list) else []
        except Exception:
            return []
    return []


def guardar_memoria_perlas(historial_reportes: list) -> None:
    try:
        with open(ARCHIVO_MEMORIA_PERLAS, "w", encoding="utf-8") as f:
            json.dump(historial_reportes[-2:], f, indent=2)
    except Exception as e:
        log.warning(f"Error guardando memoria perlas: {e}")


def cargar_historial() -> dict:
    hoy = ahora_art().strftime("%Y-%m-%d")
    base = {
        "fecha": hoy,
        "mencionadas": {},
        "resumen_dia": [],
        "resumen_enviado_hoy": False,
        "ultimo_envio_excel": "",
        "posta": {},
        "graduadas_pre_explosion": {},
        "verdes_hoy": [],
        "oro_hoy": [],
        "historial_completo": {},
    }
    if os.path.exists(HISTORIAL_FILE):
        try:
            with open(HISTORIAL_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)

            base["ultimo_envio_excel"] = data.get("ultimo_envio_excel", "")
            hist_comp = data.get("historial_completo")
            base["historial_completo"] = hist_comp if isinstance(hist_comp, dict) else {}

            raw_posta = data.get("posta") or data.get("secuencia") or data.get("seguimiento_verde") or {}
            posta_limpia = {}
            for sym, info in raw_posta.items():
                base_sym = sym[:-4] if sym.endswith("USDT") else sym
                if base_sym in EXCL_RADAR:
                    continue
                try:
                    f_det = _parsear_fecha_excel(info.get("fecha_iso", hoy))
                    dias_activa = (ahora_art().date() - f_det).days
                    etapa = int(info.get("etapa", info.get("paso", info.get("estrellas", 1))))
                    max_dias = 7 if etapa == 3 else LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"]
                    if dias_activa <= max_dias:
                        p_ini = float(info.get("precio_inicio", info.get("precio_deteccion", 0.0)))
                        if p_ini > 0 and etapa >= 1:
                            info["fecha_iso"] = f_det.strftime("%Y-%m-%d")
                            info["precio_inicio"] = p_ini
                            info["etapa"] = min(3, etapa)
                            info["paso"] = info["etapa"]
                            info["estrellas"] = info["etapa"]
                            info["dias_activa"] = dias_activa
                            posta_limpia[sym] = info
                except Exception:
                    continue
            base["posta"] = posta_limpia

            grad_limpia = {}
            for sym, info in data.get("graduadas_pre_explosion", {}).items():
                try:
                    f_det = _parsear_fecha_excel(info.get("fecha_iso", hoy))
                    if (ahora_art().date() - f_det).days <= LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"]:
                        info["fecha_iso"] = f_det.strftime("%Y-%m-%d")
                        grad_limpia[sym] = info
                except Exception:
                    continue
            base["graduadas_pre_explosion"] = grad_limpia

            if data.get("fecha") == hoy:
                base["mencionadas"] = data.get("mencionadas", {})
                base["resumen_dia"] = data.get("resumen_dia", [])
                base["resumen_enviado_hoy"] = data.get("resumen_enviado_hoy", False)
                base["verdes_hoy"] = data.get("verdes_hoy", [])
                base["oro_hoy"] = data.get("oro_hoy", [])
        except Exception as e:
            log.warning(f"Error cargando {HISTORIAL_FILE}: {e}")
    return base


def guardar_historial(historial: dict) -> None:
    try:
        with open(HISTORIAL_FILE, "w", encoding="utf-8") as f:
            json.dump(historial, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error guardando historial: {e}")


def cargar_mapa_pre_explosion() -> dict:
    mapa_pre = {}
    if not os.path.exists(HISTORIAL_GANADORAS_FILE):
        return mapa_pre
    try:
        with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
            dg = json.load(f)
        if not isinstance(dg, dict):
            return mapa_pre

        for sym, info in (dg.get("registro_verdes") or {}).items():
            tk = str(info.get("ticker") or (sym[:-4] if sym.endswith("USDT") else sym)).strip().upper()
            if not tk:
                continue
            mapa_pre[tk] = {
                "en_pre_explosion": True,
                "es_oro": bool(info.get("es_oro", False)),
                "origen": str(info.get("origen") or "PRE_EXPLOSION").upper(),
                "estado": str(info.get("estado") or "PENDIENTE").upper(),
                "fecha_verde": str(info.get("fecha_verde") or "")[:10],
                "subida_real_pct": float(info.get("subida_real_pct") or 0.0),
            }

        for fecha_d, lista_d in (dg.get("dias") or {}).items():
            if not isinstance(lista_d, list):
                continue
            for item in lista_d:
                tk = str(item.get("ticker") or item.get("base") or "").strip().upper()
                if not tk:
                    continue
                prev = mapa_pre.get(tk, {})
                mapa_pre[tk] = {
                    "en_pre_explosion": True,
                    "es_oro": prev.get("es_oro", False) or bool(item.get("es_oro", False)),
                    "origen": prev.get("origen") or "PRE_EXPLOSION_DIARIO",
                    "estado": prev.get("estado") or "ACTIVA",
                    "fecha_verde": prev.get("fecha_verde") or str(fecha_d)[:10],
                    "subida_real_pct": max(prev.get("subida_real_pct", 0.0), float(item.get("subida_real_pct") or 0.0)),
                }
    except Exception as e:
        log.warning(f"Error leyendo confluencia Pre-Explosión: {e}")
    return mapa_pre


# ==============================================================================
# 4. CONEXIÓN BINANCE E INDICADORES TÉCNICOS
# ==============================================================================
def crear_sesion_binance() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json",
        "Cache-Control": "no-cache",
    })
    return s


def obtener_datos_completos_binance(session: requests.Session):
    _CACHE_TECNICO_CICLO.clear()
    spot_activos, tickers_spot, vol_futuros = set(), [], {}

    for url in ["https://api.binance.com/api/v3/exchangeInfo", "https://data-api.binance.vision/api/v3/exchangeInfo"]:
        try:
            res = session.get(url, timeout=12)
            if res.status_code == 200:
                spot_activos = {
                    s["symbol"] for s in res.json().get("symbols", [])
                    if s.get("status") == "TRADING" and s.get("quoteAsset") == "USDT"
                }
                if spot_activos:
                    break
        except Exception:
            continue

    for url in ["https://api.binance.com/api/v3/ticker/24hr", "https://data-api.binance.vision/api/v3/ticker/24hr"]:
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


def calcular_ema(vals: list, p: int) -> float:
    if not vals:
        return 0.0
    k = 2 / (p + 1)
    ema = vals[0]
    for v in vals[1:]:
        ema = (v * k) + (ema * (1 - k))
    return ema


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


def auditar_order_book_tactico(session: requests.Session, symbol: str) -> dict:
    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r = session.get(f"{base_url}/api/v3/depth", params={"symbol": symbol, "limit": 20}, timeout=5)
            if r.status_code == 200:
                d = r.json()
                bids, asks = d.get("bids", []), d.get("asks", [])
                if not bids or not asks:
                    continue
                b0, a0 = float(bids[0][0]), float(asks[0][0])
                spread = ((a0 - b0) / b0) * 100 if b0 > 0 else 99.0
                vb = sum(float(x[0]) * float(x[1]) for x in bids)
                va = sum(float(x[0]) * float(x[1]) for x in asks)
                ratio = round(vb / va, 2) if va > 0 else 1.0
                return {"ok": True, "spread_pct": round(spread, 3), "ratio_ba": ratio, "sano": (spread <= 0.50 and ratio >= 0.72)}
        except Exception:
            continue
    return {"ok": False, "spread_pct": 0.1, "ratio_ba": 1.0, "sano": True}


def analizar_historia_y_tecnico(session: requests.Session, symbol: str) -> dict:
    if symbol in _CACHE_TECNICO_CICLO:
        return dict(_CACHE_TECNICO_CICLO[symbol])

    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r1d = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1d", "limit": 150}, timeout=8)
            r4h = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "4h", "limit": 36}, timeout=7)
            r1h = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1h", "limit": 25}, timeout=7)
            r15m = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "15m", "limit": 10}, timeout=7)
            if r1d.status_code == 200 and r1h.status_code == 200 and r15m.status_code == 200:
                k1d, k1h, k15m = r1d.json(), r1h.json(), r15m.json()
                k4h = r4h.json() if r4h.status_code == 200 else []
                if len(k1d) < 20 or len(k1h) < 15:
                    continue

                c1d = [float(x[4]) for x in k1d]
                l1d = [float(x[3]) for x in k1d]
                h1d = [float(x[2]) for x in k1d]
                v1d = [float(x[7]) for x in k1d]

                p_act = c1d[-1]
                min_hist = min(l1d)
                max_hist = max(h1d)
                dist_min_pct = round(((p_act - min_hist) / min_hist) * 100, 1) if min_hist > 0 else 0.0
                rango_hist = max_hist - min_hist
                pos_rango_pct = round(((p_act - min_hist) / rango_hist) * 100, 1) if rango_hist > 0 else 50.0
                caida_3d_pct = round(((c1d[-1] - c1d[-4]) / c1d[-4]) * 100, 2) if len(c1d) >= 4 and c1d[-4] > 0 else 0.0

                vol_1d_rec = sum(v1d[-3:]) / 3.0
                vol_1d_base = sum(v1d[-23:-3]) / 20.0 if len(v1d) >= 23 else vol_1d_rec
                vol_1d_ratio = round(vol_1d_rec / vol_1d_base, 2) if vol_1d_base > 0 else 1.0

                if caida_3d_pct <= -12.0:
                    estructura_1d = "Caída Libre 1d"
                elif pos_rango_pct <= 35:
                    estructura_1d = "Suelo / Base 1d"
                elif pos_rango_pct <= 60:
                    estructura_1d = "Recuperación 1d"
                else:
                    estructura_1d = "Tramo Alto 1d"

                fib_tag = "Fib N/D"
                fib_sano = True
                if len(k4h) >= 12:
                    hi4 = max(float(x[2]) for x in k4h)
                    lo4 = min(float(x[3]) for x in k4h)
                    rng4 = hi4 - lo4
                    if rng4 > 0:
                        rat_fib = round((hi4 - p_act) / rng4, 2)
                        if 0.35 <= rat_fib <= 0.65:
                            fib_tag = f"Zona Dorada Fib ({rat_fib:.2f})"
                        elif rat_fib < 0.08:
                            fib_tag = f"Extendida Fib ({rat_fib:.2f})"
                            fib_sano = False
                        else:
                            fib_tag = f"Fib ({rat_fib:.2f})"

                c1h = [float(x[4]) for x in k1h]
                o1h, cl1h = float(k1h[-1][1]), c1h[-1]
                o15, cl15 = float(k15m[-1][1]), float(k15m[-1][4])

                var_1h = round(((cl1h - o1h) / o1h) * 100, 2) if o1h > 0 else 0.0
                var_15m = round(((cl15 - o15) / o15) * 100, 2) if o15 > 0 else 0.0
                rsi_1h = calcular_rsi(c1h, 14)
                ema7, ema21 = calcular_ema(c1h[-15:], 7), calcular_ema(c1h, 21)
                vela_agotada = (var_1h >= 9.5 or pos_rango_pct > LEYES_CONFIG["POS_RANGO_MAX_ROJO"])

                v_rec = sum(float(x[7]) for x in k1h[-2:]) / 2.0
                v_prev = sum(float(x[7]) for x in k1h[-12:-2]) / 10.0 if len(k1h) >= 12 else v_rec
                vol_surge = round(v_rec / v_prev, 2) if v_prev > 0 else 1.0

                prob = 20.0
                prob += 28 if vol_surge >= 1.8 else (20 if vol_surge >= 1.3 else (12 if vol_surge >= 1.05 else 0))
                prob += 15 if vol_1d_ratio >= 1.25 else (8 if vol_1d_ratio >= 0.95 else 0)
                if cl1h > ema7 > ema21:
                    ema_est, prob = "Alcista (P>EMA7>EMA21)", prob + 18
                elif cl1h > ema7:
                    ema_est, prob = "Cruce Inicial (>EMA7)", prob + 11
                else:
                    ema_est, prob = "Acumulando Base", prob + 5
                prob += 12 if 45.0 <= rsi_1h <= 66.0 else (7 if 38.0 <= rsi_1h < 45.0 else 0)
                prob += 10 if (var_1h > 0.0 and var_15m >= 0.0) else (4 if var_1h >= -0.3 else 0)
                if not fib_sano:
                    prob -= 10
                if estructura_1d == "Caída Libre 1d":
                    prob -= 25

                res_tec = {
                    "ok": True,
                    "probabilidad_pct": min(98, max(10, int(round(prob)))),
                    "var_1h": var_1h,
                    "var_15m": var_15m,
                    "caida_3d_pct": caida_3d_pct,
                    "rsi_1h": rsi_1h,
                    "ema_estado": ema_est,
                    "vol_surge": vol_surge,
                    "estructura_1d": estructura_1d,
                    "pos_rango_pct": pos_rango_pct,
                    "dist_min_pct": dist_min_pct,
                    "vol_1d_ratio": vol_1d_ratio,
                    "fib_tag": fib_tag,
                    "fib_sano": fib_sano,
                    "vela_agotada": vela_agotada,
                }
                _CACHE_TECNICO_CICLO[symbol] = res_tec
                return dict(res_tec)
        except Exception:
            continue
    return {"ok": False, "probabilidad_pct": 0}


# ==============================================================================
# 5. INTELIGENCIA DE MONEDAS PERDEDORAS Y CRUCE CONJUNTO
# ==============================================================================
def clasificar_perdedora(item: dict) -> tuple:
    pct = float(item.get("pct_24h", 0.0))
    pos = float(item.get("pos_rango", 0.5))
    if pct <= -10.0 or pos <= 0.12:
        return "CAÍDA LIBRE", "Evitar cebo apurado"
    if pos <= 0.30 and pct >= -12.0:
        return "ZONA DE PISO / REBOTE", "Vigilar reacción o cebo escalonado"
    return "RETROCESO CONTENIDO", "Evaluar soporte / estructura"


def enriquecer_perdedoras_en_conjunto(
    session: requests.Session,
    perdedoras: list,
    posta: dict,
    hist_comp: dict,
    mapa_pre: dict,
) -> list:
    """Cruza las monedas perdedoras con posta, historial y confluencia para detectar rebotes o alertar trampas."""
    hoy_iso = ahora_art().strftime("%Y-%m-%d")
    enriquecidas = []

    for it in perdedoras:
        sym = it["symbol"]
        base = it["base_asset"]
        tec = analizar_historia_y_tecnico(session, sym)
        st_rep = obtener_stats_recurrencia_coin(
            hist_comp, base, hoy_iso, mapa_pre,
            escalada_activa=(sym in posta and int(posta[sym].get("etapa", 1)) >= 2),
            es_verde_limpio=False,
        )

        en_posta = sym in posta
        etapa_posta = int(posta[sym].get("etapa", 1)) if en_posta else 0
        frena_15m = bool(tec.get("ok") and tec.get("var_15m", 0.0) >= 0.0 and tec.get("rsi_1h", 50.0) <= 42.0)

        if it["estado_perdedora"] == "CAÍDA LIBRE":
            accion_conjunta = "BLOQUEAR CEBO (RIESGO CAÍDA)"
        elif it["estado_perdedora"] == "ZONA DE PISO / REBOTE" and (frena_15m or st_rep["en_confluencia"] or st_rep["rep_efectiva"] >= 2):
            accion_conjunta = "CANDIDATA REBOTE / CEBO ESCALONADO"
        else:
            accion_conjunta = "OBSERVAR SOPORTE"

        item_out = dict(it)
        item_out.update({
            "en_posta": en_posta,
            "etapa_posta": etapa_posta,
            "rep_efectiva": st_rep["rep_efectiva"],
            "en_confluencia": st_rep["en_confluencia"],
            "tiene_invalidation": st_rep["tiene_invalidation"],
            "frena_15m": frena_15m,
            "accion_conjunta": accion_conjunta,
            "var_15m": tec.get("var_15m", 0.0),
            "rsi_1h": tec.get("rsi_1h", 50.0),
            "estructura_1d": tec.get("estructura_1d", "1d"),
        })
        enriquecidas.append(item_out)

    return enriquecidas


# ==============================================================================
# 6. LEYES, PRIORIDAD, SIMILITUD TEMPORAL Y POSTA DE COLORES
# ==============================================================================
def evaluar_senal_prioridad(
    apariciones: int,
    escalada_color: bool,
    confluencia_cazador: bool,
    solo_pre_explosion: bool = False,
    es_verde_limpio: bool = False,
) -> dict:
    rep = max(1, int(apariciones or 1))
    if rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] and escalada_color:
        return {
            "accion": "PRIORIDAD_MAXIMA",
            "prioridad_rank": 6,
            "probabilidad_est": BENCHMARK_CONVERSION["RECURRENCIA_3_MAS_ESCALADA"],
            "motivo": f"Recurrencia >=3 + Escalada ({BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}%)",
        }
    if escalada_color:
        return {
            "accion": "OPERAR_ESCALADA",
            "prioridad_rank": 5,
            "probabilidad_est": BENCHMARK_CONVERSION["ESCALADA_COLOR_SI"],
            "motivo": f"Escalada Color SÍ ({BENCHMARK_CONVERSION['ESCALADA_COLOR_SI']}%)",
        }
    if confluencia_cazador:
        return {
            "accion": "OPERAR_CONFLUENCIA",
            "prioridad_rank": 4,
            "probabilidad_est": BENCHMARK_CONVERSION["CONFLUENCIA_CAZADOR_PRE"],
            "motivo": f"Confluencia Cazador+Pre ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)",
        }
    if solo_pre_explosion and rep > 1:
        return {
            "accion": "OBSERVAR_PRE_EXPLOSION",
            "prioridad_rank": 3,
            "probabilidad_est": BENCHMARK_CONVERSION["SOLO_PRE_EXPLOSION"],
            "motivo": f"Solo Pre-Explosión ({BENCHMARK_CONVERSION['SOLO_PRE_EXPLOSION']}%)",
        }
    if es_verde_limpio and rep >= 2:
        return {
            "accion": "OBSERVAR_VERDE_BASE",
            "prioridad_rank": 2,
            "probabilidad_est": BENCHMARK_CONVERSION["VERDE_INICIAL_TODAS"],
            "motivo": f"Verde Limpio Rep {rep} ({BENCHMARK_CONVERSION['VERDE_INICIAL_TODAS']}%)",
        }
    if rep == 1:
        return {
            "accion": "DESCARTAR_BAJA_CONV",
            "prioridad_rank": 0,
            "probabilidad_est": BENCHMARK_CONVERSION["APARICION_SOLA_1"],
            "motivo": f"1 Aparición Sola ({BENCHMARK_CONVERSION['APARICION_SOLA_1']}%)",
        }
    return {
        "accion": "DESCARTAR_BAJA_CONV",
        "prioridad_rank": 1,
        "probabilidad_est": BENCHMARK_CONVERSION["SIN_ESCALADA_NO"],
        "motivo": f"Sin Escalada NO ({BENCHMARK_CONVERSION['SIN_ESCALADA_NO']}%)",
    }


def _bucketizar_dias_subida(dias_est: float, etapa: int = 1) -> dict:
    d = max(0.5, round(float(dias_est), 1))
    if d <= 2.2:
        return {"dias_estimados": d, "ventana_dias": "0-2 días", "etiqueta_tiempo": f"⚡ Inminente (0-2d • ~{d:.1f}d)", "uso_operativo": "ROJO_DISPARO_INMEDIATO" if etapa >= 2 else "ACELERACION_CORTA_2D"}
    if d <= 4.2:
        return {"dias_estimados": d, "ventana_dias": "2-4 días", "etiqueta_tiempo": f"🎯 Corto Plazo (2-4d • ~{d:.1f}d)", "uso_operativo": "ROJO_COMPRIMIDO_2_4D" if etapa == 3 else "PRIORIDAD_SEMANAL_2_4D"}
    if d <= 6.2:
        return {"dias_estimados": d, "ventana_dias": "4-6 días", "etiqueta_tiempo": f"📅 Semanal (4-6d • ~{d:.1f}d)", "uso_operativo": "PROGRAMAR_SEMANA_VERDE_4_6D"}
    if d <= 8.2:
        return {"dias_estimados": d, "ventana_dias": "6-8 días", "etiqueta_tiempo": f"🗓️ Semanal+ (6-8d • ~{d:.1f}d)", "uso_operativo": "PROGRAMAR_SEMANA_VERDE_6_8D"}
    return {"dias_estimados": d, "ventana_dias": "8-10+ días", "etiqueta_tiempo": f"⏳ Maduración Lenta (8-10d+ • ~{d:.1f}d)", "uso_operativo": "SIEMBRA_MADURACION_8_10D"}


def estimar_ventana_tiempo_similitud(hist_comp: dict, tec: dict, stats_rep: dict, etapa: int = 1, dias_maduracion_actual: int = 0) -> dict:
    est_actual = str(tec.get("estructura_1d") or "").lower()
    pr_actual = float(tec.get("pos_rango_pct", 50.0))
    rep_actual = int(stats_rep.get("rep_efectiva", 1))
    conf_actual = bool(stats_rep.get("en_confluencia", False))

    muestras_dias = []
    for reg in (hist_comp or {}).values():
        if float(reg.get("max_gain_pct") or 0.0) < 6.0:
            continue
        t_horas = float(reg.get("tiempo_pico_h") or 0.0)
        if t_horas <= 0:
            et_reg = int(reg.get("etapa_max", 1))
            t_horas = 42.0 if et_reg == 3 else (96.0 if et_reg == 2 else 156.0)
        dias_reg = max(0.5, min(14.0, t_horas / 24.0))
        peso = 1
        est_reg = str(reg.get("estructura_1d") or "").lower()
        if est_actual and est_actual[:6] in est_reg:
            peso += 2
        if int(reg.get("etapa_max", 1)) == int(etapa):
            peso += 2
        if bool(reg.get("en_confluencia", False)) == conf_actual and conf_actual:
            peso += 1
        muestras_dias.extend([dias_reg] * peso)

    if muestras_dias:
        muestras_ord = sorted(muestras_dias)
        base_dias = muestras_ord[len(muestras_ord) // 2]
    else:
        if etapa == 3:
            base_dias = 2.5 if pr_actual >= 60.0 else 3.8
        elif etapa == 2:
            base_dias = 4.5 if rep_actual >= 3 else 5.8
        else:
            base_dias = 6.5 if (rep_actual >= 3 or conf_actual) else 8.8

    if etapa == 3 and pr_actual >= 55.0:
        base_dias -= 0.8
    if conf_actual:
        base_dias -= 0.7
    if rep_actual >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]:
        base_dias -= 0.5
    if dias_maduracion_actual > 0:
        base_dias = max(1.0, base_dias - min(dias_maduracion_actual * 0.5, 3.5))

    res_bucket = _bucketizar_dias_subida(base_dias, etapa=etapa)
    res_bucket["muestras_similares"] = len(muestras_dias)
    return res_bucket


def evaluar_salud_entrada_verde(mkt: dict, tec: dict):
    chg_24h = float(mkt.get("cambio_f", mkt.get("pct_24h", 0.0)))
    if chg_24h <= LEYES_CONFIG["CAIDA_24H_MAX_PCT"]:
        return False, "CAIDA_LIBRE_24H"
    if tec.get("var_1h", 0.0) <= -2.5 and tec.get("var_15m", 0.0) < 0:
        return False, "RETROCESO_ABIERTO_1H"
    if "Acumulando Base" in str(tec.get("ema_estado", "")) and tec.get("var_1h", 0.0) <= -1.2:
        return False, "DEBAJO_EMA7_SIN_PISO"
    if tec.get("dist_min_pct", 0.0) < LEYES_CONFIG["DIST_MIN_1D_MIN_PCT"]:
        return False, "PEGADA_A_MINIMO_SIN_REBOTE"
    if tec.get("pos_rango_pct", 50.0) > LEYES_CONFIG["POS_RANGO_1D_MAX_VERDE"]:
        return False, "EXTENDIDA_TECHO_1D"
    return True, "POTENCIAL_SUBIDA_LIMPIO"


def auditar_historial_profundo_amarillo(hist_comp: dict, ticker: str, tec: dict, var_seq: float, stats_rep: dict):
    t_up = str(ticker).strip().upper()
    falsos_previos = invalidaciones = laterales_muertos = rebotes_reales = 0
    for reg in (hist_comp or {}).values():
        if str(reg.get("ticker") or "").strip().upper() != t_up:
            continue
        res = str(reg.get("resultado_real") or "").upper()
        max_dd = float(reg.get("max_dd_pct") or 0.0)
        max_g = float(reg.get("max_gain_pct") or 0.0)
        if "INVALIDADA" in res or max_dd <= LEYES_CONFIG["DD_INVALIDACION_PCT"]:
            invalidaciones += 1
        if max_dd <= LEYES_CONFIG["DD_MAX_VERDE_PCT"] and max_g < 4.0:
            falsos_previos += 1
        if "LATERAL" in res and max_g < LEYES_CONFIG["SUBIDA_MIN_LATERAL_PCT"]:
            laterales_muertos += 1
        if "REBOTE_EXITOSO" in res or max_g >= 8.0:
            rebotes_reales += 1

    if invalidaciones >= 1 and rebotes_reales < 2 and not stats_rep.get("en_confluencia"):
        return False, "FALSO_VERDE_DESCARTADO", f"Historial con invalidación previa (DD <= {LEYES_CONFIG['DD_INVALIDACION_PCT']}%)"
    if var_seq <= LEYES_CONFIG["DD_MAX_VERDE_PCT"]:
        return False, "FALSO_VERDE_DESCARTADO", f"Cayó primero en secuencia ({var_seq:+.2f}%)"
    if falsos_previos >= 2 and rebotes_reales == 0:
        return False, "FALSO_VERDE_DESCARTADO", f"Reincidente en Falsos Verdes ({falsos_previos})"
    if laterales_muertos >= 3 and rebotes_reales == 0 and not stats_rep.get("en_confluencia"):
        return False, "FALSO_VERDE_DESCARTADO", f"Lateral muerto histórico ({laterales_muertos})"
    if tec.get("estructura_1d") == "Caída Libre 1d":
        return False, "FALSO_VERDE_DESCARTADO", "Estructura 1D en Caída Libre"
    return True, "POTENCIAL_VERDE_CONFIRMADO", f"Potencial Verde Confirmado (Wins: {rebotes_reales} | Rep: {stats_rep.get('rep_efectiva', 1)})"


def obtener_stats_recurrencia_coin(hist_comp: dict, ticker: str, fecha_hoy_iso=None, mapa_pre=None, escalada_activa=False, es_verde_limpio=False) -> dict:
    t_up = str(ticker).strip().upper()
    total_rep = veces_roja = veces_amarilla = veces_win = 0
    tiene_invalidation = ya_contada_hoy = False

    for reg in (hist_comp or {}).values():
        if str(reg.get("ticker") or "").strip().upper() != t_up:
            continue
        total_rep += 1
        if fecha_hoy_iso and str(reg.get("fecha_deteccion", ""))[:10] == fecha_hoy_iso:
            ya_contada_hoy = True
        et = int(reg.get("etapa_max", 1))
        et_lbl = str(reg.get("etiqueta_etapa", "")).upper()
        if et == 3 or "ROJ" in et_lbl:
            veces_roja += 1
        elif et == 2 or "AMAR" in et_lbl:
            veces_amarilla += 1
        res = str(reg.get("resultado_real") or "").upper()
        max_dd = float(reg.get("max_dd_pct") or 0.0)
        max_g = float(reg.get("max_gain_pct") or 0.0)
        if "INVALIDADA" in res or max_dd <= LEYES_CONFIG["DD_INVALIDACION_PCT"]:
            tiene_invalidation = True
        if "REBOTE_EXITOSO" in res or max_g >= 8.0:
            veces_win += 1

    rep_efectiva = total_rep if ya_contada_hoy else (total_rep + 1)
    escalo_color = bool(escalada_activa or veces_amarilla >= 1 or veces_roja >= 1)
    info_pre = (mapa_pre or {}).get(t_up, {})
    en_confluencia = bool(info_pre.get("en_pre_explosion", False))
    solo_pre = bool(en_confluencia and total_rep == 0)

    eval_prio = evaluar_senal_prioridad(
        apariciones=rep_efectiva,
        escalada_color=escalo_color,
        confluencia_cazador=en_confluencia,
        solo_pre_explosion=solo_pre,
        es_verde_limpio=es_verde_limpio,
    )
    return {
        "total_rep": total_rep,
        "rep_efectiva": rep_efectiva,
        "veces_roja": veces_roja,
        "veces_amarilla": veces_amarilla,
        "veces_win": veces_win,
        "escalo_color": escalo_color,
        "escalo_roja": veces_roja >= 1,
        "en_confluencia": en_confluencia,
        "es_oro_pre": bool(info_pre.get("es_oro", False)),
        "tiene_invalidation": tiene_invalidation,
        "prob_historica_segmento": eval_prio["probabilidad_est"],
        "accion_prioridad": eval_prio["accion"],
        "prioridad_rank": eval_prio["prioridad_rank"],
        "motivo_prioridad": eval_prio["motivo"],
    }


def calcular_score_similitud_ley6(tec: dict, stats_rep: dict, dias_activa=0, escalo_activa=False) -> float:
    score = 0.0
    rep = stats_rep.get("rep_efectiva", 1)
    score += min(rep, 5) * 4.0
    if rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]:
        score += 6.0
    if escalo_activa or stats_rep.get("escalo_roja", False):
        score += 24.0
    elif stats_rep.get("escalo_color", False):
        score += 16.0
    if stats_rep.get("en_confluencia", False):
        score += 12.0
    score += min(stats_rep.get("veces_win", 0), 4) * 3.0
    pr = float(tec.get("pos_rango_pct", 50.0))
    if 15.0 <= pr <= 55.0:
        score += 16.0
    elif pr < 15.0:
        score += 9.0
    elif pr <= 65.0:
        score += 7.0
    if tec.get("vol_surge", 1.0) >= 1.25:
        score += 5.0
    if 45.0 <= tec.get("rsi_1h", 50.0) <= 66.0:
        score += 5.0
    if dias_activa > LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"]:
        score -= 35.0
    return round(max(0.0, min(100.0, score)), 1)


def clasificar_modo_operativo_leyes(etapa: int, tec: dict, stats_rep: dict, info_posta=None, hoy_date=None):
    info_posta = info_posta or {}
    hoy_date = hoy_date or ahora_art().date()
    rep = stats_rep.get("rep_efectiva", 1)
    escalo = stats_rep.get("escalo_color", False) or (etapa >= 2)
    en_conf = stats_rep.get("en_confluencia", False)
    pr = float(tec.get("pos_rango_pct", 50.0))
    f_ini = _parsear_fecha_excel(info_posta.get("fecha_iso", hoy_date.strftime("%Y-%m-%d")))
    dias_mad = max(0, (hoy_date - f_ini).days)

    if dias_mad > LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"] and etapa < 3:
        return "ROTAR_CAPITAL_LEY5", dias_mad
    if etapa == 3:
        cumple_ley3 = (
            (rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf)
            and escalo
            and (LEYES_CONFIG["POS_RANGO_MIN_ROJO"] <= pr <= LEYES_CONFIG["POS_RANGO_MAX_ROJO"] or en_conf)
            and info_posta.get("certificada_etapa1", False)
        )
        return ("MODO_2_ROJO_CONFLUENCIA" if en_conf else "MODO_2_ROJO_COMPRIMIDO") if cumple_ley3 else "ROJO_RETENIDO_FILTRO_LEY3", dias_mad
    if etapa == 2:
        f_chg = _parsear_fecha_excel(info_posta.get("fecha_cambio_iso", hoy_date.strftime("%Y-%m-%d")))
        dias_chg = max(0, (hoy_date - f_chg).days)
        if dias_chg <= LEYES_CONFIG["VENTANA_AMARILLO_RECIENTE_DIAS"] and (rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf):
            return "PRIORIDAD_A_SEMANAL_LEY4", dias_mad
        return "OBSERVACION_AMARILLO", dias_mad
    if en_conf and rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]:
        return "MODO_1_CONFLUENCIA_ELITE", dias_mad
    if rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf or stats_rep.get("veces_win", 0) >= 1:
        return "MODO_1_VERDE_TOP", dias_mad
    return "RADAR_VERDE_ACUMULANDO_REP", dias_mad


def inyectar_prioridad_en_etapa2(sym, base, p_act, motivo, rep_hist=1, ventana_tiempo="2-4 días", dias_est=3.0, score_ley6=70.0, conv_est=69.8):
    hoy_iso = ahora_art().strftime("%Y-%m-%d")
    ts_now = ahora_art().strftime("%Y-%m-%d %H:%M")
    data_g = {"ultima_actualizacion": ts_now, "dias": {}, "ultimo_reporte_semanal": "", "registro_verdes": {}}
    if os.path.exists(HISTORIAL_GANADORAS_FILE):
        try:
            with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                data_g = loaded
        except Exception:
            pass

    reg = data_g.setdefault("registro_verdes", {})
    if sym not in reg:
        reg[sym] = {
            "symbol": sym, "ticker": base, "fecha_verde": hoy_iso, "ts_verde": ts_now,
            "precio_verde": float(p_act), "es_oro": False, "origen": "CAZADOR_TACTICO_PRIORIDAD_IA",
            "estado": "PENDIENTE", "cumple_ley1": True, "recurrencia_cazador": int(rep_hist),
            "ventana_tiempo_est": ventana_tiempo, "dias_subida_est": float(dias_est),
            "score_ley6": float(score_ley6), "conv_historica_pct": float(conv_est),
            "motivo_pase_etapa1": motivo[:160], "fecha_ganadora": "", "precio_ganadora": 0.0,
            "subida_real_pct": 0.0, "subida_24h_dia_pct": 0.0, "dias_demora": None,
        }
    else:
        reg[sym]["cumple_ley1"] = True
        reg[sym]["recurrencia_cazador"] = max(int(reg[sym].get("recurrencia_cazador") or 1), int(rep_hist))
        reg[sym]["ventana_tiempo_est"] = ventana_tiempo
        reg[sym]["dias_subida_est"] = float(dias_est)
        reg[sym]["score_ley6"] = max(float(reg[sym].get("score_ley6") or 0.0), float(score_ley6))
        if reg[sym].get("estado") == "RETENIDA_LEY1":
            reg[sym]["estado"] = "PENDIENTE"

    try:
        with open(HISTORIAL_GANADORAS_FILE, "w", encoding="utf-8") as f:
            json.dump(data_g, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error inyectando en {HISTORIAL_GANADORAS_FILE}: {e}")


def seleccionar_silenciosas_con_gemini(candidatas: list, historial_previo: list) -> list:
    bloqueados = {item for rep in historial_previo for item in rep}
    pool = [c for c in candidatas if c["symbol"] not in bloqueados]
    if len(pool) < 7:
        pool = candidatas
    pool_ordenado = sorted(pool, key=lambda x: x["factor_vol"] * (0.5 + x["pos_rango"]), reverse=True)[:22]
    if not GEMINI_API_KEY or genai is None or not pool_ordenado:
        return pool_ordenado[:7]
    try:
        client = genai.Client(api_key=GEMINI_API_KEY)
        resumen = [
            f"{c['base_asset']}: precio={formatear_precio(c['lastPrice_f'])}, var24h={c['pct_24h']:+.2f}%, "
            f"posRango={int(c['pos_rango']*100)}%, volUSDT={int(c['quoteVolume_f']):,}, presion=x{c['factor_vol']:.1f}"
            for c in pool_ordenado
        ]
        prompt = (
            "Analista cuantitativo Binance Spot. De estas altcoins (< $5 USD, en verde, sin stablecoins), "
            "elige exactamente los 7 tickers con mejor acumulación silenciosa alcista. "
            "Devuelve SOLO los 7 tickers separados por coma:\n" + "\n".join(resumen)
        )
        for mod in MODELOS_GEMINI:
            try:
                res = client.models.generate_content(model=mod, contents=prompt)
                if res and res.text:
                    elegidos = [x.strip().upper().replace("USDT", "") for x in res.text.split(",")]
                    mapa = {c["base_asset"]: c for c in pool_ordenado}
                    sel = [mapa[s] for s in elegidos if s in mapa]
                    for c in pool_ordenado:
                        if len(sel) >= 7:
                            break
                        if c not in sel:
                            sel.append(c)
                    return sel[:7]
            except Exception:
                continue
    except Exception as e:
        log.warning(f"Fallback Gemini silenciosas: {e}")
    return pool_ordenado[:7]


def certificar_graduacion_ia(session, sym, base, tec, var_seq, stats_rep=None, info_tiempo=None):
    if tec.get("estructura_1d") == "Caída Libre 1d" or var_seq < LEYES_CONFIG["DD_MAX_VERDE_PCT"]:
        return False, 30, "Bloqueada Ley 1: Caída libre / retroceso abierto sin piso"
    if tec.get("vela_agotada"):
        return False, 35, "Bloqueada Ley 3: Vela agotada / extendida tras estirón"
    ob = auditar_order_book_tactico(session, sym)
    if not ob.get("sano", True) or not tec.get("fib_sano", True):
        return False, 45, f"Bloqueada por blindaje (OB ratio {ob['ratio_ba']}x, {tec.get('fib_tag', '')})"

    rep_ef = (stats_rep or {}).get("rep_efectiva", 1)
    en_conf = (stats_rep or {}).get("en_confluencia", False)
    v_tiempo = (info_tiempo or {}).get("etiqueta_tiempo", "2-4 días")
    blindaje = min(98, int(tec["probabilidad_pct"] + (8 if ob["ratio_ba"] >= 1.1 else 0) + (5 if rep_ef >= 3 else 0) + (4 if en_conf else 0)))
    nota_cert = f"Confirmada Rojo ({tec.get('fib_tag', '')} | OB {ob['ratio_ba']}x | Rep {rep_ef} | {v_tiempo})"

    if GEMINI_API_KEY and genai is not None:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            prompt = (
                "Gestor Certificador IA Spot bajo 6 Leyes. Evalúa si hay compresión real y liquidez segura:\n"
                f"Moneda: {base} | Seq: {var_seq:+.2f}% | Rep: {rep_ef} | Conf: {'SI' if en_conf else 'NO'} | "
                f"Prob: {tec['probabilidad_pct']}% | Est: {tec['estructura_1d']} | RSI: {tec['rsi_1h']} | OB: {ob['ratio_ba']}x\n"
                'Responde SOLO JSON válido: {"aprobar":true,"blindaje_pct":84,"motivo":"resumen corto"}'
            )
            for mod in MODELOS_GEMINI:
                try:
                    res = client.models.generate_content(model=mod, contents=prompt)
                    if res and res.text:
                        raw = res.text.strip()
                        if "{" in raw and "}" in raw:
                            raw = raw[raw.find("{"):raw.rfind("}") + 1]
                        d = json.loads(raw)
                        return bool(d.get("aprobar", True)), int(d.get("blindaje_pct", blindaje)), str(d.get("motivo") or nota_cert)[:125]
                except Exception:
                    continue
        except Exception:
            pass
    return True, blindaje, nota_cert


def gemini_destacar_verdes(candidatos: list):
    if not candidatos:
        return {}, "Sin monedas limpias en Verde en este ciclo."
    top10 = sorted(
        candidatos,
        key=lambda x: (x.get("prioridad_rank", 0), x.get("score_ley6", 0), x.get("en_confluencia", False), x.get("probabilidad_pct", 0)),
        reverse=True,
    )[:LEYES_CONFIG["TOP_IA_PRESELECCION"]]

    defecto = {
        x["base"]: f"Destacada 1⭐ [{x.get('accion_prioridad', 'OBSERVAR')} {x.get('prob_historica_segmento', 43.2)}%] ({x['estructura_1d']}, Rep {x.get('rep_efectiva', 1)})."
        for x in top10[:2]
    }
    dictamen = f"Flujo 4 Fases + Perdedoras: Rep>=3+Escalada ({BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}%) | Confluencia ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)."

    if not GEMINI_API_KEY or genai is None:
        return defecto, dictamen

    try:
        client = genai.Client(api_key=GEMINI_API_KEY)
        lineas = "\n".join([
            f"- {x['base']}: prob={x['probabilidad_pct']}%, rep={x.get('rep_efectiva', 1)}, conf={'SI' if x.get('en_confluencia') else 'NO'}, 1d={x['estructura_1d']}, RSI={x['rsi_1h']}"
            for x in top10
        ])
        prompt = (
            "Analista cuantitativo Spot. Del Top 10 Verde ya filtrado, elegí hasta 2 tickers con mayor similitud a ganadoras.\n"
            f"{lineas}\n"
            'Responde SOLO JSON válido: {"destacadas_verde":[{"symbol":"S1","motivo":"..."}],"dictamen":"..."}'
        )
        for mod in MODELOS_GEMINI:
            try:
                res = client.models.generate_content(model=mod, contents=prompt)
                if res and res.text:
                    raw = res.text.strip()
                    if "{" in raw and "}" in raw:
                        raw = raw[raw.find("{"):raw.rfind("}") + 1]
                    data = json.loads(raw)
                    mapa = {x["base"]: x for x in top10}
                    picks = {}
                    for d in (data.get("destacadas_verde") or [])[:2]:
                        s = str(d.get("symbol", "")).strip().upper()
                        if s in mapa:
                            picks[s] = str(d.get("motivo") or defecto.get(s) or "Destacada IA")[:95]
                    if picks:
                        return picks, str(data.get("dictamen") or dictamen)[:140]
            except Exception:
                continue
    except Exception as e:
        log.warning(f"Fallback Gemini verdes: {e}")
    return defecto, dictamen


def pasa_filtro_amarillo(tec: dict, var_seq: float) -> bool:
    return (
        var_seq >= -2.5
        and tec.get("estructura_1d") != "Caída Libre 1d"
        and tec["rsi_1h"] <= 70.0
        and (tec["probabilidad_pct"] >= 52 or tec["vol_surge"] >= 1.20 or tec["vol_1d_ratio"] >= 1.15 or tec["var_1h"] >= 0.30)
    )


def pasa_filtro_rojo(tec: dict, var_seq: float, en_confluencia: bool = False) -> bool:
    pr = float(tec.get("pos_rango_pct", 50.0))
    en_rango = (LEYES_CONFIG["POS_RANGO_MIN_ROJO"] <= pr <= LEYES_CONFIG["POS_RANGO_MAX_ROJO"]) or en_confluencia
    return (
        var_seq >= -0.8
        and tec.get("estructura_1d") != "Caída Libre 1d"
        and not tec.get("vela_agotada", False)
        and en_rango
        and tec["rsi_1h"] <= 73.0
        and tec["probabilidad_pct"] >= 68
        and (tec["vol_surge"] >= 1.15 or tec["vol_1d_ratio"] >= 1.15)
    )


# ==============================================================================
# 7. PASOS DE LA CADENA UNIFICADA
# ==============================================================================
def paso_1_cargar_estado_y_confluencia(ctx: dict) -> dict:
    log.info("[PASO 1/8] Cargando estado, memoria y confluencia...")
    ctx["hist"] = cargar_historial()
    ctx["mapa_pre"] = cargar_mapa_pre_explosion()
    ctx["mem_perlas"] = cargar_memoria_perlas()
    return ctx


def paso_2_obtener_mercado_binance(ctx: dict) -> dict:
    log.info("[PASO 2/8] Consultando Binance Spot y Futuros...")
    ctx["session"] = crear_sesion_binance()
    activos, datos_spot, vol_fut = obtener_datos_completos_binance(ctx["session"])
    ctx["activos"] = activos
    ctx["datos_spot"] = datos_spot
    ctx["vol_fut"] = vol_fut
    ctx["mercado_ok"] = bool(datos_spot and activos)
    return ctx


def paso_3_preparar_bloques_y_perdedoras(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 3/8] Preparando bloques de mercado + análisis de perdedoras...")
    todos, web_spot, web_volumen = {}, [], []
    vistos = set()

    for t in ctx["datos_spot"]:
        sym = t.get("symbol", "")
        if not sym.endswith("USDT") or sym not in ctx["activos"]:
            continue
        base = sym[:-4]
        if any(x in base for x in ["UP", "DOWN", "BULL", "BEAR"]):
            continue
        try:
            lp = float(t["lastPrice"])
            vq_spot = float(t["quoteVolume"])
            hp = float(t["highPrice"])
            lowp = float(t["lowPrice"])
            pct_24h = float(t["priceChangePercent"])
            if lp <= 0:
                continue
            base_24h = (lp / (1.0 + (pct_24h / 100.0))) if pct_24h > -99.9 else float(t.get("openPrice", lp))
            rango = hp - lowp
            vol_total_mercado = vq_spot + ctx["vol_fut"].get(sym, 0.0)
            pos_rango = ((lp - lowp) / rango) if rango > 0 else 0.5
            item = dict(t)
            item.update({
                "base_asset": base,
                "base_24h_f": base_24h,
                "lastPrice_f": lp,
                "pct_24h": pct_24h,
                "quoteVolume_f": vq_spot,
                "vol_mercado_f": vol_total_mercado,
                "highPrice_f": hp,
                "lowPrice_f": lowp,
                "pct_rango": (rango / lp) * 100,
                "pos_rango": pos_rango,
            })
            item["estado_perdedora"], item["lectura_perdedora"] = clasificar_perdedora(item)
            todos[sym] = item
            vistos.add(sym)
            if base not in EXCL_BASE:
                if vol_total_mercado >= 100_000:
                    web_spot.append(item)
                if vol_total_mercado >= 1_000_000:
                    web_volumen.append(item)
        except Exception:
            continue

    ganadoras = sorted([t for t in web_spot if t["pct_24h"] > 0], key=lambda x: x["pct_24h"], reverse=True)[:7]
    perdedoras_raw = sorted([t for t in web_spot if t["pct_24h"] < 0], key=lambda x: x["pct_24h"])[:7]
    acum_24h = sorted(web_volumen, key=lambda x: x["vol_mercado_f"], reverse=True)[:7]

    cand_sil = []
    for t in web_spot:
        if not re.match(r"^[A-Z0-9]+$", t["base_asset"]):
            continue
        if t["lastPrice_f"] < PRECIO_MAX_SILENCIOSA and 0.40 <= t["pct_24h"] <= 7.50 and t["pct_rango"] >= 1.20 and t["pos_rango"] >= 0.50 and t["quoteVolume_f"] >= 1_500_000:
            vol_m = min(t["quoteVolume_f"] / 1_000_000, 60.0)
            t["factor_vol"] = max(1.3, round(1.2 + ((vol_m / max(t["pct_rango"], 1.0)) * 0.25), 1))
            cand_sil.append(t)
    if len(cand_sil) < 7:
        for t in web_spot:
            if not re.match(r"^[A-Z0-9]+$", t["base_asset"]):
                continue
            if t not in cand_sil and t["lastPrice_f"] < PRECIO_MAX_SILENCIOSA and 0.15 <= t["pct_24h"] <= 9.0 and t["pct_rango"] >= 1.0 and t["quoteVolume_f"] >= 1_000_000:
                vol_m = min(t["quoteVolume_f"] / 1_000_000, 60.0)
                t["factor_vol"] = max(1.2, round(1.1 + ((vol_m / max(t["pct_rango"], 1.0)) * 0.25), 1))
                cand_sil.append(t)

    silenciosa = seleccionar_silenciosas_con_gemini(cand_sil, ctx["mem_perlas"])
    guardar_memoria_perlas(ctx["mem_perlas"] + [[t["symbol"] for t in silenciosa]])
    favoritas = [todos[f"{s}USDT"] for s in FAVORITAS_BASE if f"{s}USDT" in todos]

    perdedoras = enriquecer_perdedoras_en_conjunto(
        ctx["session"], perdedoras_raw, ctx["hist"].get("posta", {}), ctx["hist"].get("historial_completo", {}), ctx["mapa_pre"]
    )
    mapa_perdedoras = {p["symbol"]: p for p in perdedoras}

    ctx["todos_mkt"] = todos
    ctx["web_spot"] = web_spot
    ctx["perdedoras"] = perdedoras
    ctx["mapa_perdedoras"] = mapa_perdedoras
    ctx["bloques_mercado"] = {
        "ganadoras": ganadoras,
        "perdedoras": perdedoras,
        "acum_24h": acum_24h,
        "silenciosa": silenciosa,
        "favoritas": favoritas,
    }
    return ctx


def paso_4_ejecutar_posta_en_conjunto(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 4/8] Ejecutando posta de colores integrada con perdedoras...")

    historial = ctx["hist"]
    mapa_pre = ctx["mapa_pre"]
    mapa_perd = ctx["mapa_perdedoras"]
    session = ctx["session"]

    menc = historial.get("mencionadas", {})
    for sym in list(menc.keys()):
        menc[sym] -= 1
        if menc[sym] <= 0:
            del menc[sym]

    hist_comp = historial.get("historial_completo", {})
    cand = []
    for it in ctx["web_spot"]:
        sym, base = it["symbol"], it["base_asset"]
        if base in EXCL_RADAR or not re.match(r"^[A-Z0-9]+$", base) or base.endswith("B"):
            continue
        p, chg, vol = it["lastPrice_f"], it["pct_24h"], it["quoteVolume_f"]
        pres = (vol / 1_000_000) / max(it["pct_rango"], 1.0)
        it_c = {
            "symbol": sym, "base": base, "base_24h_f": it["base_24h_f"],
            "precio_f": p, "cambio_f": chg, "vol_f": vol,
            "high_f": it["highPrice_f"], "low_f": it["lowPrice_f"], "presion": pres,
        }
        if sym not in menc and (0.000001 <= p < 5.00 and 600_000 <= vol <= 25_000_000 and -3.0 <= chg <= 6.5):
            cand.append(it_c)

    posta = historial.get("posta", {})
    verdes_hoy = set(historial.get("verdes_hoy", []))
    hoy_dt = ahora_art().date()
    hoy_iso, hoy_corta = hoy_dt.strftime("%Y-%m-%d"), ahora_art().strftime("%d/%m")
    alertas = []

    for sym in list(posta.keys()):
        info = posta[sym]
        mkt = ctx["todos_mkt"].get(sym)
        if not mkt:
            continue
        tec = analizar_historia_y_tecnico(session, sym)
        if not tec["ok"]:
            continue

        p_act = float(mkt["lastPrice_f"])
        p_ini = float(info.get("precio_inicio", p_act))
        var_seq = ((p_act - p_ini) / p_ini) * 100 if p_ini > 0 else 0.0
        f_det = _parsear_fecha_excel(info.get("fecha_iso", hoy_iso))
        dias_mad = max(0, (hoy_dt - f_det).days)
        etapa_prev = int(info.get("etapa", 1))
        perd_info = mapa_perd.get(sym)

        if (
            var_seq <= LEYES_CONFIG["DD_INVALIDACION_PCT"]
            or tec.get("estructura_1d") == "Caída Libre 1d"
            or (perd_info and perd_info.get("estado_perdedora") == "CAÍDA LIBRE" and var_seq < -2.0)
            or (etapa_prev == 3 and var_seq >= 16.0)
            or (etapa_prev < 3 and dias_mad > LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"])
        ):
            del posta[sym]
            continue

        etapa_nueva = etapa_prev
        motivo_etapa = info.get("motivo", "")
        stats_rep = obtener_stats_recurrencia_coin(hist_comp, sym[:-4], hoy_iso, mapa_pre, escalada_activa=(etapa_prev >= 2), es_verde_limpio=True)
        rep_tot = stats_rep["rep_efectiva"]
        en_conf = stats_rep["en_confluencia"]
        info_tiempo = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=etapa_prev, dias_maduracion_actual=dias_mad)

        if etapa_prev == 1:
            if pasa_filtro_amarillo(tec, var_seq):
                es_pot_real, dictamen_f1, razon_f1 = auditar_historial_profundo_amarillo(hist_comp, sym[:-4], tec, var_seq, stats_rep)
                if not es_pot_real:
                    del posta[sym]
                    continue
                etapa_nueva = 2
                info["fecha_cambio_iso"] = hoy_iso
                info["dictamen_filtro1_amarillo"] = dictamen_f1
                stats_rep = obtener_stats_recurrencia_coin(hist_comp, sym[:-4], hoy_iso, mapa_pre, escalada_activa=True, es_verde_limpio=True)
                info_tiempo = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=2, dias_maduracion_actual=dias_mad)
                motivo_etapa = f"Amarillo (2⭐⭐) • {dictamen_f1} | {info_tiempo['etiqueta_tiempo']} | {razon_f1}."
                if not info.get("alerta_a2", False):
                    info["alerta_a2"] = True
                    alertas.append({
                        "base": sym[:-4], "etapa": 2, "prob": tec["probabilidad_pct"], "fecha_corta": info.get("fecha_corta", hoy_corta),
                        "p_ini": p_ini, "p_act": p_act, "var_seq": var_seq, "mkt": mkt, "tec": tec, "motivo": motivo_etapa,
                        "rep": rep_tot, "en_confluencia": en_conf, "ventana_tiempo": info_tiempo["etiqueta_tiempo"],
                    })

        elif etapa_prev == 2:
            es_pot_real, _, _ = auditar_historial_profundo_amarillo(hist_comp, sym[:-4], tec, var_seq, stats_rep)
            if not es_pot_real:
                del posta[sym]
                continue
            if pasa_filtro_rojo(tec, var_seq, en_confluencia=en_conf):
                info_tiempo_r = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=3, dias_maduracion_actual=dias_mad)
                aprobada_ia, blindaje_e1, nota_e1 = certificar_graduacion_ia(session, sym, sym[:-4], tec, var_seq, stats_rep, info_tiempo_r)
                if aprobada_ia:
                    etapa_nueva = 3
                    info["fecha_cambio_iso"] = hoy_iso
                    info["certificada_etapa1"] = True
                    info["blindaje_etapa1"] = blindaje_e1
                    info_tiempo = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=3, dias_maduracion_actual=dias_mad)
                    motivo_etapa = f"🛡️ Rojo (3⭐⭐⭐ • {blindaje_e1}%) | {info_tiempo['etiqueta_tiempo']}: {nota_e1}"
                    if not info.get("alerta_a3", False):
                        info["alerta_a3"] = True
                        alertas.append({
                            "base": sym[:-4], "etapa": 3, "prob": blindaje_e1, "fecha_corta": info.get("fecha_corta", hoy_corta),
                            "p_ini": p_ini, "p_act": p_act, "var_seq": var_seq, "mkt": mkt, "tec": tec, "motivo": motivo_etapa,
                            "rep": rep_tot, "en_confluencia": en_conf, "ventana_tiempo": info_tiempo["etiqueta_tiempo"],
                        })
                else:
                    motivo_etapa = f"⏳ Retenida en Amarillo por IA: {nota_e1}"

        if etapa_nueva == 3:
            verdes_hoy.add(sym)

        modo_op, dias_mad = clasificar_modo_operativo_leyes(etapa_nueva, tec, stats_rep, info, hoy_dt)
        score_l6 = calcular_score_similitud_ley6(tec, stats_rep, dias_mad, escalo_activa=(etapa_nueva >= 2))
        info_tiempo = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=etapa_nueva, dias_maduracion_actual=dias_mad)

        info.update({
            "etapa": etapa_nueva, "paso": etapa_nueva, "estrellas": etapa_nueva,
            "prob_actual": tec["probabilidad_pct"], "precio_actual": p_act, "var_seq": round(var_seq, 2),
            "motivo": motivo_etapa, "tec": tec, "rep_efectiva": rep_tot, "en_confluencia": en_conf,
            "tiene_invalidation": stats_rep["tiene_invalidation"], "modo_leyes": modo_op,
            "score_ley6": score_l6, "dias_maduracion": dias_mad,
            "accion_prioridad": stats_rep["accion_prioridad"], "prioridad_rank": stats_rep["prioridad_rank"],
            "prob_conv_est": stats_rep["prob_historica_segmento"], "dias_estimados": info_tiempo["dias_estimados"],
            "ventana_dias": info_tiempo["ventana_dias"], "etiqueta_tiempo": info_tiempo["etiqueta_tiempo"],
            "uso_operativo": info_tiempo["uso_operativo"],
        })
        posta[sym] = info

    cand_verdes = []
    for it in sorted(cand, key=lambda x: x["presion"], reverse=True)[:30]:
        if it["symbol"] in posta:
            continue
        tec = analizar_historia_y_tecnico(session, it["symbol"])
        if not tec["ok"] or not (35 <= tec["probabilidad_pct"] <= 58):
            continue
        sana, _ = evaluar_salud_entrada_verde(it, tec)
        if not sana:
            continue
        st_rep = obtener_stats_recurrencia_coin(hist_comp, it["base"], hoy_iso, mapa_pre, escalada_activa=False, es_verde_limpio=True)
        if st_rep["tiene_invalidation"] and st_rep["veces_win"] < 2 and not st_rep["en_confluencia"]:
            continue
        score_l6 = calcular_score_similitud_ley6(tec, st_rep, dias_activa=0, escalo_activa=False)
        info_t_v = estimar_ventana_tiempo_similitud(hist_comp, tec, st_rep, etapa=1, dias_maduracion_actual=0)
        it.update(tec)
        it.update({
            "rep_efectiva": st_rep["rep_efectiva"], "en_confluencia": st_rep["en_confluencia"],
            "score_ley6": score_l6, "accion_prioridad": st_rep["accion_prioridad"],
            "prioridad_rank": st_rep["prioridad_rank"], "prob_historica_segmento": st_rep["prob_historica_segmento"],
            "dias_estimados": info_t_v["dias_estimados"], "ventana_dias": info_t_v["ventana_dias"],
            "etiqueta_tiempo": info_t_v["etiqueta_tiempo"], "uso_operativo": info_t_v["uso_operativo"],
        })
        cand_verdes.append(it)

    picks_1star, dictamen = gemini_destacar_verdes(cand_verdes)

    for it in cand_verdes:
        sym, base = it["symbol"], it["base"]
        if base in picks_1star and sym not in posta:
            posta[sym] = {
                "symbol": sym, "base": base, "fecha_iso": hoy_iso, "fecha_cambio_iso": hoy_iso,
                "fecha_corta": hoy_corta, "precio_inicio": it["precio_f"], "precio_actual": it["precio_f"],
                "prob_inicio": it["probabilidad_pct"], "prob_actual": it["probabilidad_pct"], "var_seq": 0.0,
                "etapa": 1, "paso": 1, "estrellas": 1, "rep_efectiva": it["rep_efectiva"],
                "en_confluencia": it.get("en_confluencia", False), "score_ley6": it["score_ley6"],
                "accion_prioridad": it.get("accion_prioridad", "OBSERVAR_VERDE_BASE"),
                "prioridad_rank": it.get("prioridad_rank", 2), "prob_conv_est": it.get("prob_historica_segmento", 43.2),
                "dias_estimados": it.get("dias_estimados", 6.0), "ventana_dias": it.get("ventana_dias", "4-6 días"),
                "etiqueta_tiempo": it.get("etiqueta_tiempo", "📅 Semanal (4-6d)"),
                "uso_operativo": it.get("uso_operativo", "PROGRAMAR_SEMANA_VERDE_4_6D"),
                "motivo": picks_1star[base],
                "tec": {
                    "var_1h": it["var_1h"], "rsi_1h": it["rsi_1h"], "ema_estado": it["ema_estado"],
                    "vol_surge": it["vol_surge"], "estructura_1d": it["estructura_1d"],
                    "pos_rango_pct": it["pos_rango_pct"], "vol_1d_ratio": it["vol_1d_ratio"], "fib_tag": it.get("fib_tag", ""),
                },
                "alerta_a2": False, "alerta_a3": False,
            }
        menc[sym] = 2
        if sym not in historial["resumen_dia"]:
            historial["resumen_dia"].append(sym)

    verdes_fmt, amarillas_fmt, rojas_fmt = [], [], []
    cand_verdes.sort(key=lambda x: (x.get("prioridad_rank", 0), x.get("score_ley6", 0), x.get("en_confluencia", False), x.get("probabilidad_pct", 0)), reverse=True)
    for it in cand_verdes[:LEYES_CONFIG["TOP_FINAL_VERDE"]]:
        sym, base = it["symbol"], it["base"]
        en_p1 = sym in posta and int(posta[sym].get("etapa", 1)) == 1
        d_p = posta.get(sym, {})
        verdes_fmt.append({
            "symbol": sym, "base": base, "estrellas": 1 if en_p1 else 0,
            "probabilidad_pct": it["probabilidad_pct"], "score_ley6": it.get("score_ley6", 0),
            "rep_efectiva": it.get("rep_efectiva", 1), "en_confluencia": it.get("en_confluencia", False),
            "accion_prioridad": d_p.get("accion_prioridad", it.get("accion_prioridad", "OBSERVAR_VERDE_BASE")),
            "prob_conv_est": d_p.get("prob_conv_est", it.get("prob_historica_segmento", 43.2)),
            "dias_estimados": d_p.get("dias_estimados", it.get("dias_estimados", 6.0)),
            "ventana_dias": d_p.get("ventana_dias", it.get("ventana_dias", "4-6 días")),
            "etiqueta_tiempo": d_p.get("etiqueta_tiempo", it.get("etiqueta_tiempo", "📅 Semanal (4-6d)")),
            "uso_operativo": d_p.get("uso_operativo", it.get("uso_operativo", "PROGRAMAR_SEMANA_VERDE_4_6D")),
            "precio_inicio": float(d_p.get("precio_inicio", it["precio_f"])),
            "precio_f": it["precio_f"], "base_24h_f": it["base_24h_f"], "cambio_f": it["cambio_f"],
            "high_f": it["high_f"], "low_f": it["low_f"], "var_seq": float(d_p.get("var_seq", 0.0)),
            "fecha_corta": d_p.get("fecha_corta", hoy_corta), "motivo_ia": d_p.get("motivo", "") if en_p1 else "",
            "var_1h": it["var_1h"], "rsi_1h": it["rsi_1h"], "vol_surge": it["vol_surge"],
            "estructura_1d": it["estructura_1d"], "fib_tag": it.get("fib_tag", ""), "color_hex": "#00e676",
        })

    for sym, d in posta.items():
        mkt = ctx["todos_mkt"].get(sym)
        if not mkt:
            continue
        tec = d.get("tec") or analizar_historia_y_tecnico(session, sym)
        p_ini = float(d.get("precio_inicio", mkt["lastPrice_f"]))
        p_act = float(mkt["lastPrice_f"])
        var_real = ((p_act - p_ini) / p_ini) * 100 if p_ini > 0 else 0.0
        etapa = int(d.get("etapa", 1))
        item_posta = {
            "symbol": sym, "base": sym[:-4], "estrellas": etapa,
            "probabilidad_pct": int(d.get("blindaje_etapa1", d.get("prob_actual", tec.get("probabilidad_pct", 50)))),
            "score_ley6": d.get("score_ley6", 50.0), "rep_efectiva": d.get("rep_efectiva", 1),
            "en_confluencia": d.get("en_confluencia", False), "certificada_etapa1": bool(d.get("certificada_etapa1", False)),
            "tiene_invalidation": bool(d.get("tiene_invalidation", False)),
            "accion_prioridad": d.get("accion_prioridad", "OPERAR_ESCALADA" if etapa >= 2 else "OBSERVAR_VERDE_BASE"),
            "prob_conv_est": d.get("prob_conv_est", 67.2 if etapa >= 2 else 43.2),
            "modo_leyes": d.get("modo_leyes", ""), "dias_estimados": d.get("dias_estimados", 4.0 if etapa >= 2 else 6.0),
            "ventana_dias": d.get("ventana_dias", "2-4 días" if etapa == 3 else "4-6 días"),
            "etiqueta_tiempo": d.get("etiqueta_tiempo", "🎯 Corto Plazo (2-4d)"),
            "uso_operativo": d.get("uso_operativo", "ROJO_COMPRIMIDO_2_4D" if etapa == 3 else "PROGRAMAR_SEMANA_VERDE_4_6D"),
            "precio_inicio": p_ini, "precio_f": p_act, "base_24h_f": mkt["base_24h_f"], "cambio_f": mkt["pct_24h"],
            "high_f": mkt["highPrice_f"], "low_f": mkt["lowPrice_f"], "var_seq": round(var_real, 2),
            "fecha_corta": d.get("fecha_corta", hoy_corta), "motivo_ia": d.get("motivo", ""),
            "var_1h": tec.get("var_1h", 0.0), "rsi_1h": tec.get("rsi_1h", 50.0), "vol_surge": tec.get("vol_surge", 1.0),
            "estructura_1d": tec.get("estructura_1d", "1d"), "fib_tag": tec.get("fib_tag", ""),
            "color_hex": "#ffd600" if etapa == 2 else "#ff1744",
        }
        if etapa == 2:
            amarillas_fmt.append(item_posta)
        elif etapa == 3:
            rojas_fmt.append(item_posta)

    rojas_fmt.sort(key=lambda x: (x["modo_leyes"].startswith("MODO_2_ROJO"), x.get("prob_conv_est", 0), x["probabilidad_pct"]), reverse=True)
    amarillas_fmt.sort(key=lambda x: (x["modo_leyes"] == "PRIORIDAD_A_SEMANAL_LEY4", x.get("prob_conv_est", 0), x["probabilidad_pct"]), reverse=True)

    historial.update({"mencionadas": menc, "posta": posta, "verdes_hoy": sorted(list(verdes_hoy))})
    guardar_historial(historial)

    ctx["grupos_posta"] = {"ROJO": rojas_fmt[:LEYES_CONFIG["CUPO_MAX_MODO2"]], "AMARILLO": amarillas_fmt[:8], "VERDE": verdes_fmt}
    ctx["dictamen_posta"] = dictamen
    ctx["alertas_posta"] = alertas
    return ctx


def _evaluar_evolucion_historica_binance(session, sym, fecha_iso, p_inicio, p_actual_mkt):
    try:
        dt_ini = datetime.strptime(_parsear_fecha_excel(fecha_iso).strftime("%Y-%m-%d"), "%Y-%m-%d").replace(tzinfo=TZ_ART)
        start_ms = int(dt_ini.timestamp() * 1000)
    except Exception:
        return None
    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r = session.get(f"{base_url}/api/v3/klines", params={"symbol": sym, "interval": "1h", "startTime": start_ms, "limit": 120}, timeout=7)
            if r.status_code == 200:
                kl = r.json()
                if not kl or p_inicio <= 0:
                    continue
                highs = [float(x[2]) for x in kl]
                lows = [float(x[3]) for x in kl]
                closes = [float(x[4]) for x in kl]
                max_p = max(highs + ([p_actual_mkt] if p_actual_mkt > 0 else []))
                min_p = min(lows + ([p_actual_mkt] if p_actual_mkt > 0 else []))
                return {
                    "precio_max": round(max_p, 8),
                    "precio_min": round(min_p, 8),
                    "max_gain_pct": round(((max_p - p_inicio) / p_inicio) * 100, 2),
                    "max_dd_pct": round(((min_p - p_inicio) / p_inicio) * 100, 2),
                    "tiempo_pico_h": round(float(highs.index(max(highs)) + 1), 1) if highs else 0.0,
                    "ret_24h_pct": round(((closes[min(23, len(closes) - 1)] - p_inicio) / p_inicio) * 100, 2) if len(closes) >= 12 else None,
                    "ret_48h_pct": round(((closes[min(47, len(closes) - 1)] - p_inicio) / p_inicio) * 100, 2) if len(closes) >= 36 else None,
                    "ret_72h_pct": round(((closes[min(71, len(closes) - 1)] - p_inicio) / p_inicio) * 100, 2) if len(closes) >= 60 else None,
                }
        except Exception:
            continue
    return None


def _cargar_filas_excel_en_historial(hist_comp: dict):
    base_source = next((c for c in [EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE, PRECISION_V3_FILE] if c and os.path.exists(c)), None)
    if not base_source:
        return
    try:
        wb = openpyxl.load_workbook(base_source, data_only=True)
        if "3_REGISTRO_MAESTRO" in wb.sheetnames:
            ws = wb["3_REGISTRO_MAESTRO"]
            for r in range(5, ws.max_row + 1):
                fec, mon = ws.cell(r, 2).value, ws.cell(r, 6).value
                if not fec or not mon:
                    continue
                fecha_dt = _parsear_fecha_excel(fec)
                fecha = fecha_dt.strftime("%Y-%m-%d")
                moneda = str(mon).strip().upper()
                sym = f"{moneda}USDT"
                key = f"{sym}_{fecha}"
                cat = str(ws.cell(r, 7).value or "VERDE").strip().upper()
                etapa_lbl = str(ws.cell(r, 8).value or "").strip()
                etapa_max = 3 if ("ROJ" in cat or "3⭐⭐⭐" in etapa_lbl) else (2 if ("AMAR" in cat or "2⭐⭐" in etapa_lbl) else 1)
                p_ini = float(ws.cell(r, 9).value or 0.0)
                p_max = float(ws.cell(r, 14).value or 0.0)
                sub_raw = ws.cell(r, 15).value
                dd_raw = ws.cell(r, 16).value
                t_pico_raw = ws.cell(r, 17).value
                max_gain_pct = round(float(sub_raw) * 100.0, 2) if isinstance(sub_raw, (int, float)) else (round(((p_max - p_ini) / p_ini) * 100.0, 2) if p_ini > 0 and p_max > 0 else 0.0)
                max_dd_pct = round(float(dd_raw) * 100.0, 2) if isinstance(dd_raw, (int, float)) else 0.0

                entry = hist_comp.get(key, {})
                entry.update({
                    "id": key, "symbol": sym, "ticker": moneda, "fecha_deteccion": fecha,
                    "etapa_max": max(int(entry.get("etapa_max", 1)), etapa_max),
                    "etiqueta_etapa": etapa_lbl or ("3⭐⭐⭐ ROJO CERTIFICADO" if etapa_max == 3 else ("2⭐⭐ AMARILLO" if etapa_max == 2 else "1⭐ VERDE")),
                    "precio_inicio": p_ini if p_ini > 0 else float(entry.get("precio_inicio") or 0.0),
                    "precio_actual": float(entry.get("precio_actual") or p_max or p_ini or 0.0),
                    "precio_max": max(float(entry.get("precio_max") or 0.0), p_max, p_ini),
                    "max_gain_pct": max(float(entry.get("max_gain_pct") or 0.0), max_gain_pct),
                    "max_dd_pct": max_dd_pct,
                    "tiempo_pico_h": float(t_pico_raw) if isinstance(t_pico_raw, (int, float)) and float(t_pico_raw) > 0 else float(entry.get("tiempo_pico_h") or 0.0),
                    "estructura_1d": str(ws.cell(r, 21).value or entry.get("estructura_1d") or "1d").strip(),
                    "fib_tag": str(ws.cell(r, 22).value or entry.get("fib_tag") or "").strip(),
                    "rsi_1h": float(ws.cell(r, 23).value) if isinstance(ws.cell(r, 23).value, (int, float)) else entry.get("rsi_1h", 50.0),
                    "resultado_real": str(ws.cell(r, 24).value or entry.get("resultado_real") or "EN_MADURACION (<=3d)").strip(),
                })
                hist_comp[key] = entry
    except Exception as e:
        log.warning(f"Error cargando historial desde Excel: {e}")


def paso_5_consolidar_historial_klines(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 5/8] Consolidando historial y klines...")

    hist_comp = ctx["hist"].setdefault("historial_completo", {})
    _cargar_filas_excel_en_historial(hist_comp)

    hoy_iso = ahora_art().strftime("%Y-%m-%d")
    hoy_dt = ahora_art().date()

    for it_v in ctx["grupos_posta"].get("VERDE", []):
        sym = it_v["symbol"]
        key = f"{sym}_{hoy_iso}"
        p_ini = float(it_v.get("precio_inicio") or it_v.get("precio_f") or 0.0)
        p_act = float(it_v.get("precio_f") or p_ini)
        if key not in hist_comp and p_ini > 0:
            hist_comp[key] = {
                "id": key, "symbol": sym, "ticker": it_v.get("base", sym[:-4]),
                "fecha_deteccion": hoy_iso, "etapa_max": 1,
                "etiqueta_etapa": "1⭐ VERDE" if int(it_v.get("estrellas", 0)) >= 1 else "VERDE RADAR TOP 5",
                "precio_inicio": p_ini, "precio_actual": p_act, "probabilidad": int(it_v.get("probabilidad_pct", 45)),
                "estructura_1d": it_v.get("estructura_1d", "Suelo / Base 1d"), "fib_tag": it_v.get("fib_tag", ""),
                "rsi_1h": float(it_v.get("rsi_1h", 50.0)), "vol_surge": float(it_v.get("vol_surge", 1.0)),
                "ventana_dias": it_v.get("ventana_dias", "4-6 días"), "motivo": it_v.get("motivo_ia") or "Top 5 Verde Limpio",
                "auditada_completa": False,
            }

    for sym, info in ctx["hist"].get("posta", {}).items():
        f_iso = _parsear_fecha_excel(info.get("fecha_iso", hoy_iso)).strftime("%Y-%m-%d")
        key = f"{sym}_{f_iso}"
        etapa = int(info.get("etapa", 1))
        etiqueta = "3⭐⭐⭐ ROJO CERTIFICADO" if etapa == 3 else ("2⭐⭐ AMARILLO" if etapa == 2 else "1⭐ VERDE")
        tec = info.get("tec") or {}
        p_ini = float(info.get("precio_inicio", 0.0))
        p_act = float(info.get("precio_actual", p_ini))
        if key not in hist_comp:
            hist_comp[key] = {
                "id": key, "symbol": sym, "ticker": sym[:-4], "fecha_deteccion": f_iso,
                "etapa_max": etapa, "etiqueta_etapa": etiqueta, "precio_inicio": p_ini, "precio_actual": p_act,
                "probabilidad": int(info.get("blindaje_etapa1", info.get("prob_actual", 50))),
                "estructura_1d": tec.get("estructura_1d", "1d"), "fib_tag": tec.get("fib_tag", ""),
                "rsi_1h": tec.get("rsi_1h", 50.0), "vol_surge": tec.get("vol_surge", 1.0),
                "ventana_dias": info.get("ventana_dias", "4-6 días"), "motivo": info.get("motivo", ""),
                "auditada_completa": False,
            }
        else:
            reg = hist_comp[key]
            if etapa >= int(reg.get("etapa_max", 1)):
                reg["etapa_max"] = etapa
                reg["etiqueta_etapa"] = etiqueta
            if p_act > 0:
                reg["precio_actual"] = p_act

    actualizaciones_klines = 0
    for key, reg in hist_comp.items():
        sym = reg["symbol"]
        tk_up = str(reg.get("ticker") or sym[:-4]).strip().upper()
        reg["en_confluencia"] = bool(ctx["mapa_pre"].get(tk_up, {}).get("en_pre_explosion", False))
        mkt = ctx["todos_mkt"].get(sym, {})
        p_act = float(mkt.get("lastPrice_f") or reg.get("precio_actual") or 0.0)
        if p_act > 0:
            reg["precio_actual"] = p_act
        p_ini = float(reg.get("precio_inicio") or 0.0)
        if p_ini <= 0:
            continue
        d_det = _parsear_fecha_excel(reg.get("fecha_deteccion", hoy_iso))
        reg["fecha_deteccion"] = d_det.strftime("%Y-%m-%d")
        dias_trans = (hoy_dt - d_det).days

        if not reg.get("auditada_completa") and actualizaciones_klines < MAX_BACKFILL_KLINES_POR_CICLO:
            ev = _evaluar_evolucion_historica_binance(ctx["session"], sym, reg["fecha_deteccion"], p_ini, p_act)
            actualizaciones_klines += 1
            if ev:
                reg.update(ev)
                if dias_trans >= 5:
                    reg["auditada_completa"] = True

        var_actual = round(((p_act - p_ini) / p_ini) * 100, 2) if p_act > 0 else 0.0
        reg["var_actual_pct"] = var_actual
        max_g = float(reg.get("max_gain_pct") if reg.get("max_gain_pct") is not None else max(0.0, var_actual))
        max_dd = float(reg.get("max_dd_pct") if reg.get("max_dd_pct") is not None else min(0.0, var_actual))
        reg["max_gain_pct"], reg["max_dd_pct"] = max_g, max_dd

        res_prev = str(reg.get("resultado_real") or "").strip()
        if max_g >= 8.0:
            reg["resultado_real"] = "REBOTE_EXITOSO (>=+8%)"
        elif max_g >= 4.0 and res_prev in ("", "EN_MADURACION (<=3d)", "LATERAL_SIN_IMPULSO", "INVALIDADA (<-7%)"):
            reg["resultado_real"] = "AVANCE_MODERADO (+4% a +8%)"
        elif not res_prev:
            reg["resultado_real"] = "EN_MADURACION (<=3d)" if dias_trans <= 3 else ("INVALIDADA (<-7%)" if max_dd <= -7.0 else "LATERAL_SIN_IMPULSO")

    guardar_historial(ctx["hist"])
    ctx["hist_comp"] = hist_comp
    return ctx


def paso_6_asistente_ia_y_prioridad(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 6/8] Ejecutando Asistente IA con contexto de perdedoras...")

    hist_comp = ctx["hist_comp"]
    grupos = ctx["grupos_posta"]
    mapa_pre = ctx["mapa_pre"]
    mapa_perd = ctx["mapa_perdedoras"]
    registros = list(hist_comp.values())
    total = len(registros)
    hoy_iso = ahora_art().strftime("%Y-%m-%d")
    hoy_corta = ahora_art().strftime("%d/%m")

    exitosos = [r for r in registros if r.get("max_gain_pct", 0.0) >= 6.0]
    tasa_exito = round((len(exitosos) / total) * 100, 1) if total > 0 else 0.0
    prom_max_gain = round(sum(r.get("max_gain_pct", 0.0) for r in registros) / total, 2) if total > 0 else 0.0
    dds_ganadoras = [abs(r.get("max_dd_pct", 0.0)) for r in exitosos if r.get("max_dd_pct") is not None]
    dd_tipico = round(sorted(dds_ganadoras)[len(dds_ganadoras) // 2], 2) if dds_ganadoras else 3.8
    stop_sugerido = round(min(7.5, max(3.5, dd_tipico + 1.2)), 1)

    stats_etapas = []
    for et, nombre_et in [(3, "3⭐⭐⭐ ROJO CERTIFICADO"), (2, "2⭐⭐ AMARILLO"), (1, "1⭐ VERDE")]:
        sub = [r for r in registros if int(r.get("etapa_max", 1)) == et]
        if sub:
            ok_sub = [r for r in sub if r.get("max_gain_pct", 0.0) >= 6.0]
            dds_sub = [abs(r.get("max_dd_pct", 0.0)) for r in ok_sub] or [abs(r.get("max_dd_pct", 0.0)) for r in sub]
            dd_med = round(sorted(dds_sub)[len(dds_sub) // 2], 2) if dds_sub else 3.5
            stats_etapas.append({
                "categoria": nombre_et, "cantidad": len(sub), "aciertos_6pct": len(ok_sub),
                "efectividad_pct": round((len(ok_sub) / len(sub)) * 100, 1),
                "max_gain_prom_pct": round(sum(r.get("max_gain_pct", 0.0) for r in sub) / len(sub), 2),
                "dd_previo_mediano_pct": -dd_med, "stop_optimo_pct": -round(min(7.5, max(3.5, dd_med + 1.2)), 1),
            })

    stats_estructuras = []
    for est_1d in ["Suelo / Base 1d", "Recuperación 1d", "Tramo Alto 1d"]:
        sub = [r for r in registros if est_1d.lower() in str(r.get("estructura_1d", "")).lower()]
        if sub:
            ok_sub = [r for r in sub if r.get("max_gain_pct", 0.0) >= 6.0]
            dds_sub = [abs(r.get("max_dd_pct", 0.0)) for r in sub]
            dd_med = round(sorted(dds_sub)[len(dds_sub) // 2], 2) if dds_sub else 3.5
            stats_estructuras.append({
                "categoria": est_1d, "cantidad": len(sub), "aciertos_6pct": len(ok_sub),
                "efectividad_pct": round((len(ok_sub) / len(sub)) * 100, 1),
                "max_gain_prom_pct": round(sum(r.get("max_gain_pct", 0.0) for r in sub) / len(sub), 2),
                "dd_previo_mediano_pct": -dd_med, "stop_optimo_pct": -round(min(7.5, max(3.5, dd_med + 1.2)), 1),
            })

    activas_eval, vistas = [], set()
    for grp_name in ["ROJO", "AMARILLO", "VERDE"]:
        for it in grupos.get(grp_name, []):
            sym = it["symbol"]
            if sym in vistas:
                continue
            vistas.add(sym)
            est = int(it.get("estrellas", 0))
            st_rep = obtener_stats_recurrencia_coin(hist_comp, it["base"], hoy_iso, mapa_pre, escalada_activa=(grp_name in ("ROJO", "AMARILLO")), es_verde_limpio=True)
            rep_ef, en_conf = st_rep["rep_efectiva"], st_rep["en_confluencia"]
            perd_ref = mapa_perd.get(sym)
            en_caida_libre = bool(perd_ref and perd_ref.get("estado_perdedora") == "CAÍDA LIBRE")
            bloqueo_inval = en_caida_libre or (st_rep["tiene_invalidation"] and st_rep["veces_win"] < 2 and not en_conf)

            es_prio_e2 = (
                not bloqueo_inval
                and (
                    (grp_name == "ROJO" and (rep_ef >= 3 or en_conf))
                    or (grp_name == "AMARILLO" and en_conf and float(it.get("score_ley6", 0)) >= 70.0)
                    or (grp_name == "AMARILLO" and rep_ef >= 3 and float(it.get("score_ley6", 0)) >= 72.0)
                )
            )
            destino_ia = "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN)" if es_prio_e2 else f"SEGUIMIENTO_{grp_name} (ETAPA 1)"
            stop_coin = -stop_sugerido if est >= 2 else -round(stop_sugerido + 0.8, 1)

            activas_eval.append({
                "symbol": sym, "ticker": it["base"], "etapa_actual": grp_name, "estrellas": est,
                "blindaje_pct": it.get("probabilidad_pct", 50), "conv_historica_segmento_pct": st_rep["prob_historica_segmento"],
                "accion_prioridad": st_rep["accion_prioridad"], "destino_ia": destino_ia, "pasa_etapa2": es_prio_e2,
                "score_ley6": it.get("score_ley6", 50.0), "recurrencia": rep_ef, "en_confluencia": en_conf,
                "dias_estimados": it.get("dias_estimados", 4.0), "ventana_dias": it.get("ventana_dias", "4-6 días"),
                "etiqueta_tiempo": it.get("etiqueta_tiempo", "📅 Semanal (4-6d)"),
                "uso_operativo": "EVITAR_CAIDA_LIBRE" if en_caida_libre else it.get("uso_operativo", "PROGRAMAR_SEMANA_VERDE_4_6D"),
                "precio_inicio": it.get("precio_inicio", it.get("precio_f", 0.0)), "precio_actual": it.get("precio_f", 0.0),
                "var_seq_pct": it.get("var_seq", 0.0), "estructura_1d": it.get("estructura_1d", ""),
                "fib_tag": it.get("fib_tag", ""), "rsi_1h": it.get("rsi_1h", 50.0), "vol_surge": it.get("vol_surge", 1.0),
                "stop_sugerido_pct": stop_coin, "horizonte_horas": int(round(float(it.get("dias_estimados", 3.0)) * 24)),
                "accion_matriz": f"{destino_ia} | {'CAÍDA LIBRE' if en_caida_libre else it.get('uso_operativo', '')}",
                "dictamen_ia": it.get("motivo_ia") or f"[{destino_ia}] {it.get('etiqueta_tiempo', '')} | Rep {rep_ef} | Score {it.get('score_ley6', 50)}.",
            })

    activas_eval.sort(key=lambda x: (x["pasa_etapa2"], x["estrellas"], x["conv_historica_segmento_pct"], x["score_ley6"], -x["dias_estimados"]), reverse=True)

    rebotes_perd = [p["base_asset"] for p in ctx["perdedoras"] if p["estado_perdedora"] == "ZONA DE PISO / REBOTE"]
    libres_perd = [p["base_asset"] for p in ctx["perdedoras"] if p["estado_perdedora"] == "CAÍDA LIBRE"]
    diagnostico_global = (
        f"Base de {total} señales auditadas | Perdedoras en piso/rebote: {', '.join(rebotes_perd) or 'ninguna'} | "
        f"Evitar caídas libres: {', '.join(libres_perd) or 'ninguna'}. Stop óptimo: -{stop_sugerido}%."
    )

    grad = ctx["hist"].get("graduadas_pre_explosion", {})
    ranking_prioridad_etapa2 = [a for a in activas_eval if a["pasa_etapa2"]]
    seguimiento_etapa1 = [a for a in activas_eval if not a["pasa_etapa2"]]

    for p_item in ranking_prioridad_etapa2:
        sym = p_item["symbol"]
        grad[sym] = {
            "symbol": sym, "base": p_item["ticker"], "estrellas": p_item["estrellas"],
            "probabilidad_pct": int(p_item["blindaje_pct"]), "precio_ref": float(p_item["precio_actual"]),
            "fecha_iso": hoy_iso, "fecha_corta": hoy_corta, "origen": "CAZADOR_TACTICO_PRIORIDAD_IA",
            "certificada_etapa1": True, "cumple_ley1": True, "en_confluencia": p_item["en_confluencia"],
            "recurrencia_cazador": p_item["recurrencia"], "ventana_tiempo_est": p_item["ventana_dias"],
            "dias_subida_est": p_item["dias_estimados"], "accion_prioridad": p_item["accion_prioridad"],
            "prob_conv_est": p_item["conv_historica_segmento_pct"], "blindaje_etapa1": int(p_item["blindaje_pct"]),
        }
        inyectar_prioridad_en_etapa2(
            sym=sym, base=p_item["ticker"], p_act=float(p_item["precio_actual"]),
            motivo=p_item["dictamen_ia"], rep_hist=p_item["recurrencia"],
            ventana_tiempo=p_item["ventana_dias"], dias_est=p_item["dias_estimados"],
            score_ley6=p_item["score_ley6"], conv_est=p_item["conv_historica_segmento_pct"],
        )

    ctx["hist"]["graduadas_pre_explosion"] = grad
    guardar_historial(ctx["hist"])

    reporte_ia = {
        "etapa": "CENTRAL_CRIPTO_TOTAL",
        "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
        "total_senales_historicas": total,
        "tasa_exito_6pct": tasa_exito,
        "prom_max_gain_pct": prom_max_gain,
        "dd_tipico_previo_rebote_pct": -dd_tipico,
        "stop_optimo_sugerido_pct": -stop_sugerido,
        "benchmark_conversion_filtros": BENCHMARK_CONVERSION,
        "diagnostico_global": diagnostico_global,
        "auditoria_por_etapa": stats_etapas,
        "auditoria_por_estructura": stats_estructuras,
        "ranking_prioridad_etapa2": ranking_prioridad_etapa2,
        "seguimiento_verde_amarillo": seguimiento_etapa1,
        "senales_activas_evaluadas": activas_eval,
        "perdedoras_analizadas": ctx["perdedoras"],
    }
    try:
        with open(REPORTE_IA_TACTICO_FILE, "w", encoding="utf-8") as f:
            json.dump(reporte_ia, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error guardando {REPORTE_IA_TACTICO_FILE}: {e}")

    ctx["reporte_ia"] = reporte_ia
    return ctx


# ==============================================================================
# 8. EXCEL MAESTRO DE 6 HOJAS + GRÁFICOS + TELEGRAM
# ==============================================================================
def _map_etapa_a_cat(etiqueta_etapa: str) -> str:
    up = str(etiqueta_etapa or "").upper()
    if "ROJ" in up or "3⭐⭐⭐" in up:
        return "ROJA"
    if "AMAR" in up or "2⭐⭐" in up:
        return "AMARILLA"
    return "VERDE"


def _crear_libro_base_desde_cero():
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "1_RESUMEN_MENSUAL_IA"
    ws2 = wb.create_sheet("2_RADAR_ACTIVO_IA")
    ws3 = wb.create_sheet("3_REGISTRO_MAESTRO")
    ws4 = wb.create_sheet("4_RANKING_MONEDAS")
    ws5 = wb.create_sheet("5_AUDITORIA_SETUPS")
    ws6 = wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")

    HDR_FILL = PatternFill("solid", fgColor="1E293B")
    SUBHDR_FILL = PatternFill("solid", fgColor="334155")
    FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    FONT_SUB = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    THIN = Side(style="thin", color="CBD5E1")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    for ws, tit in [
        (ws1, "CENTRAL CRIPTO TOTAL • RESUMEN MENSUAL IA"),
        (ws2, "CENTRAL CRIPTO TOTAL • RADAR ACTIVO IA & PRIORIDAD ETAPA 2"),
        (ws3, "CENTRAL CRIPTO TOTAL • REGISTRO MAESTRO CONSOLIDADO"),
        (ws4, "CENTRAL CRIPTO TOTAL • RANKING MAESTRO DE MONEDAS ÚNICAS"),
        (ws5, "CENTRAL CRIPTO TOTAL • AUDITORÍA DE SETUPS Y CALIBRACIÓN"),
        (ws6, "CENTRAL CRIPTO TOTAL • EMBUDO EXCLUYENTE 6 LEYES (100%)"),
    ]:
        ws.merge_cells("A1:L1")
        ws.merge_cells("A2:L2")
        ws["A1"] = tit
        ws["A1"].font = FONT_TITLE
        ws["A2"].font = FONT_SUB
        for rb in (1, 2):
            for cb in range(1, 13):
                ws.cell(rb, cb).fill = HDR_FILL if rb == 1 else SUBHDR_FILL

    ws1["A4"] = "PERÍODO (AAAA-MM)"
    ws1["B4"] = ahora_art().strftime("%Y-%m")
    for ci, ht in enumerate(["MÉTRICA", "VALOR", "DETALLE"], 1):
        c = ws1.cell(6, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER
    for idx, (m, f_val, det) in enumerate([
        ("Señales Totales del Mes", '=COUNTIF(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4)', "Cantidad de detecciones en el período"),
        ("Aprobadas a Pre-Explosión (Ley 1)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"APROBADA_A_PRE_EXPLOSION")', "Cumplen potencial limpio + Rep>=3 + Escalada"),
        ("Confluencia Cazador + Pre-Exp", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"SÍ*")', "Detectadas en ambos radares"),
        ("Rebotes Exitosos (>= +8%)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")', "Señales que alcanzaron +8% o más"),
    ], 7):
        ws1.cell(idx, 1, m).border = BORDER
        c_v = ws1.cell(idx, 2, f_val)
        c_v.border = BORDER
        c_v.number_format = "#,##0"
        ws1.cell(idx, 3, det).border = BORDER

    for ci, ht in enumerate(["MONEDA", "ETAPA ACTUAL", "BLINDAJE IA", "PRECIO INICIO", "PRECIO ACTUAL", "VAR %", "ESTRUCTURA 1D", "VENTANA TIEMPO", "STOP ÓPTIMO", "CLASIFICACIÓN IA", "DICTAMEN IA"], 1):
        c = ws2.cell(4, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    for ci, ht in enumerate([
        "ID", "Fecha", "Período (AAAA-MM)", "Nombre Mes", "Hora", "Moneda", "Catalogación", "Etapa / Blindaje",
        "Precio Inicial ($)", "Var. 24h Detec. (%)", "Vol. 1h (x)", "Taker Buy (%)", "Contexto BTC",
        "Precio Máximo ($)", "Máx. Subida (%)", "Máx. Caída DD (%)", "Tiempo al Pico (h)", "Orden Movimiento",
        "Retorno 24h (%)", "Retorno 48h (%)", "Estructura 1D", "Fibonacci", "RSI 1h",
        "Resultado Auditado", "Pasó Pre-Exp", "Operada Trader", "Origen Dato"
    ], 1):
        c = ws3.cell(4, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    for ci, ht in enumerate([
        "N°", "Moneda", "Rep. Históricas", "Rep. Mes Actual", "Veces VERDE", "Veces AMARILLA", "Veces ROJA",
        "% Verdes", "1ª Aparición", "Última Aparición", "Mejor Subida (%)", "Peor Caída DD (%)",
        "Tiempo Prom. Pico (h)", "Veces Subió 1°", "Rebotes >= +8%", "Catalogación Dominante", "Diagnóstico / Prioridad"
    ], 1):
        c = ws4.cell(4, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    for ci, ht in enumerate(["CATEGORÍA / SETUP", "SEÑALES", "ACIERTOS >=6%", "EFECTIVIDAD %", "MÁX GAIN PROM", "DD MEDIANO", "STOP ÓPTIMO"], 1):
        c = ws5.cell(5, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    return wb


def _compilar_estadisticas_por_moneda(ws_reg):
    stats = {}
    for r in range(5, ws_reg.max_row + 1):
        mon_val = ws_reg.cell(r, 6).value
        if not mon_val:
            continue
        mon = str(mon_val).strip().upper()
        fec_val = ws_reg.cell(r, 2).value
        fec_dt = _parsear_fecha_excel(fec_val) if fec_val else None
        p_ini, p_max = ws_reg.cell(r, 9).value, ws_reg.cell(r, 14).value
        sub_raw, dd_raw = ws_reg.cell(r, 15).value, ws_reg.cell(r, 16).value
        if isinstance(sub_raw, (int, float)):
            sub_val = float(sub_raw)
        elif isinstance(p_ini, (int, float)) and isinstance(p_max, (int, float)) and float(p_ini) > 0:
            sub_val = (float(p_max) - float(p_ini)) / float(p_ini)
        else:
            sub_val = 0.0
        dd_val = float(dd_raw) if isinstance(dd_raw, (int, float)) else 0.0
        st = stats.setdefault(mon, {"f_min": fec_dt, "f_max": fec_dt, "max_sub": sub_val, "min_dd": dd_val})
        if fec_dt:
            if st["f_min"] is None or fec_dt < st["f_min"]:
                st["f_min"] = fec_dt
            if st["f_max"] is None or fec_dt > st["f_max"]:
                st["f_max"] = fec_dt
        if sub_val > st["max_sub"]:
            st["max_sub"] = sub_val
        if dd_val < st["min_dd"]:
            st["min_dd"] = dd_val
    return stats


def _aplicar_formulas_leyes_excel(wb):
    ws_res = wb["1_RESUMEN_MENSUAL_IA"]
    ws_reg = wb["3_REGISTRO_MAESTRO"]
    ws_mon = wb["4_RANKING_MONEDAS"]
    ws_aud = wb["5_AUDITORIA_SETUPS"]
    max_r_dyn = max(5000, ws_reg.max_row + 500)
    mes_actual_str = ahora_art().strftime("%Y-%m")

    for ws_tmp in (ws_res, ws_aud):
        for r in range(1, ws_tmp.max_row + 1):
            for c in range(1, ws_tmp.max_column + 1):
                val = ws_tmp.cell(r, c).value
                if isinstance(val, str) and val.startswith("=") and "3_REGISTRO_MAESTRO" in val:
                    ws_tmp.cell(r, c).value = re.sub(
                        r"(\$?[A-Z]+\$)(\d+)",
                        lambda m: f"{m.group(1)}{max_r_dyn}" if int(m.group(2)) > 100 else m.group(0),
                        val,
                    )

    HDR_FILL = PatternFill("solid", fgColor="1E293B")
    SUBHDR_FILL = PatternFill("solid", fgColor="334155")
    GREEN_SOFT = PatternFill("solid", fgColor="DCFCE7")
    AMBER_SOFT = PatternFill("solid", fgColor="FEF3C7")
    RED_SOFT = PatternFill("solid", fgColor="FEE2E2")
    BLUE_SOFT = PatternFill("solid", fgColor="DBEAFE")
    ACCENT_FILL = PatternFill("solid", fgColor="E2E8F0")
    FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    FONT_SUB = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
    FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    FONT_BODY = Font(name="Calibri", size=10, color="0F172A")
    FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="0F172A")
    THIN = Side(style="thin", color="CBD5E1")
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

    for col_idx, h_txt in [
        (28, "Filtro Caída Libre"), (29, "Filtro Falso Verde"), (30, "Recurrencia Moneda"),
        (31, "Recurrencia >= 3 (Ley 1)"), (32, "Escalada Color (🟢->🟡->🔴)"),
        (33, "Clasificación Potencial Verde"), (34, "Entrega a Pre-Explosión (Ley 1)"),
        (35, "Confluencia Cazador + Pre-Exp"), (36, "Motivo / Diagnóstico 6 Leyes"),
        (37, "Ventana Tiempo Subida (Similitud)"),
    ]:
        c = ws_reg.cell(4, col_idx, h_txt)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER

    for r in range(5, ws_reg.max_row + 1):
        if not ws_reg.cell(r, 6).value:
            continue
        ws_reg.cell(r, 3, f'=IF(B{r}="","",IF(ISNUMBER(B{r}),TEXT(B{r},"yyyy-mm"),IF(MID(B{r},3,1)="/",RIGHT(B{r},4)&"-"&MID(B{r},4,2),LEFT(B{r},7))))')
        ws_reg.cell(r, 28, f'=IF(G{r}="","",IF(OR(ISNUMBER(SEARCH("INVALIDADA",X{r})),AND(ISNUMBER(P{r}),P{r}<=-0.07),AND(ISNUMBER(J{r}),J{r}<=-0.04,R{r}="CAYÓ PRIMERO")),"CAIDA_LIBRE","OK"))')
        ws_reg.cell(r, 29, f'=IF(G{r}="","",IF(AB{r}="CAIDA_LIBRE","FALSO_VERDE_CAIDA",IF(AND(G{r}="VERDE",R{r}="CAYÓ PRIMERO",ISNUMBER(P{r}),P{r}<=-0.035),"FALSO_VERDE_CAE_1RO",IF(AND(G{r}="VERDE",R{r}="LATERAL",AND(ISNUMBER(O{r}),O{r}<0.04)),"FALSO_VERDE_LATERAL","NO_FALSO_VERDE"))))')
        ws_reg.cell(r, 30, f'=IF(F{r}="","",COUNTIF($F$5:$F${max_r_dyn},F{r}))')
        ws_reg.cell(r, 31, f'=IF(F{r}="","",IF(AD{r}>=3,"SI (>=3)","NO (<3)"))')
        ws_reg.cell(r, 32, f'=IF(F{r}="","",IF(COUNTIFS($F$5:$F${max_r_dyn},F{r},$G$5:$G${max_r_dyn},"ROJA")>=1,"SI (🟢->🟡->🔴)",IF(COUNTIFS($F$5:$F${max_r_dyn},F{r},$G$5:$G${max_r_dyn},"AMARILLA")>=1,"PARCIAL (🟢->🟡)","NO (SOLO VERDE)")))')
        ws_reg.cell(r, 33, f'=IF(G{r}="","",IF(G{r}<>"VERDE","OTRA_ETAPA ("&G{r}&")",IF(OR(AB{r}="CAIDA_LIBRE",AC{r}<>"NO_FALSO_VERDE"),"FALSO_VERDE / DESCARTAR",IF(R{r}="SUBIÓ PRIMERO","POTENCIAL_SUBIDA (ALTA)","POTENCIAL_SUBIDA (MEDIO)"))))')
        ws_reg.cell(r, 34, f'=IF(G{r}="","",IF(G{r}<>"VERDE","NO_APLICA_ETAPA",IF(LEFT(AG{r},11)="FALSO_VERDE","DESCARTADA_MALEZA",IF(AND(AD{r}>=3,LEFT(AF{r},2)="SI"),"APROBADA_A_PRE_EXPLOSION","RETENER_EN_CAZADOR"))))')
        ws_reg.cell(r, 36, f'=IF(G{r}="","",IF(G{r}<>"VERDE","Etapa "&G{r}&" en embudo interno",IF(AH{r}="DESCARTADA_MALEZA","Bloqueada: "&AC{r},IF(AH{r}="RETENER_EN_CAZADOR","Potencial limpio; falta Rep>=3 o ROJA","Cumple Ley 1 -> Pasar a Pre-Explosión"))))')
        ws_reg.cell(r, 37, f'=IF(G{r}="","",IF(AND(ISNUMBER(Q{r}),Q{r}>0),IF(Q{r}<=48,"0-2 días",IF(Q{r}<=96,"2-4 días",IF(Q{r}<=144,"4-6 días",IF(Q{r}<=192,"6-8 días","8-10+ días")))),IF(G{r}="ROJA","2-4 días",IF(G{r}="AMARILLA","4-6 días","6-8 días"))))')
        for c_i in range(28, 38):
            cell = ws_reg.cell(r, c_i)
            cell.font = FONT_BOLD if c_i in (33, 34, 35, 37) else FONT_BODY
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center" if c_i != 36 else "left", vertical="center")

    for col_idx, h_txt in [
        (18, "Recurrencia >= 3 (Ley 1)"), (19, "Escalada Color (🟢->🟡->🔴)"),
        (20, "Señales Verde Limpias"), (21, "Confluencia Pre-Exp"), (22, "Pase a Pre-Explosión Verde"),
    ]:
        c = ws_mon.cell(4, col_idx, h_txt)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER

    stats_mon_map = _compilar_estadisticas_por_moneda(ws_reg)
    for r in range(5, 505):
        mon_val = ws_mon.cell(r, 2).value
        st_m = stats_mon_map.get(str(mon_val).strip().upper()) if mon_val else None
        ws_mon.cell(r, 1, f'=IF(B{r}="","",ROW()-4)')
        ws_mon.cell(r, 3, f'=IF(B{r}="","",COUNTIF(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}))')
        ws_mon.cell(r, 4, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$C$5:$C${max_r_dyn},"{mes_actual_str}"))').number_format = "#,##0"
        ws_mon.cell(r, 5, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE"))')
        ws_mon.cell(r, 6, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"AMARILLA"))')
        ws_mon.cell(r, 7, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"ROJA"))')
        ws_mon.cell(r, 8, f'=IF(OR(B{r}="",C{r}=0),"",E{r}/C{r})').number_format = "0.0%"
        ws_mon.cell(r, 9, st_m["f_min"] if (st_m and st_m["f_min"]) else None).number_format = "dd/mm/yyyy"
        ws_mon.cell(r, 10, st_m["f_max"] if (st_m and st_m["f_max"]) else None).number_format = "dd/mm/yyyy"
        ws_mon.cell(r, 11, round(st_m["max_sub"], 4) if st_m else None).number_format = "+0.00%;-0.00%;0.00%"
        ws_mon.cell(r, 12, round(st_m["min_dd"], 4) if st_m else None).number_format = "+0.00%;-0.00%;0.00%"
        ws_mon.cell(r, 13, f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(AVERAGEIFS(\'3_REGISTRO_MAESTRO\'!$Q$5:$Q${max_r_dyn},\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}),0))')
        ws_mon.cell(r, 14, f'=IF(OR(B{r}="",C{r}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$R$5:$R${max_r_dyn},"SUBIÓ PRIMERO"))')
        ws_mon.cell(r, 15, f'=IF(OR(B{r}="",C{r}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08"))')
        ws_mon.cell(r, 18, f'=IF(B{r}="","",IF(C{r}>=3,"SI","NO"))')
        ws_mon.cell(r, 19, f'=IF(B{r}="","",IF(AND(E{r}>=1,G{r}>=1),"SI (ROJA)",IF(AND(E{r}>=1,F{r}>=1),"PARCIAL (AMAR)","NO")))')
        ws_mon.cell(r, 20, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$AG$5:$AG${max_r_dyn},"POTENCIAL_SUBIDA*"))')
        ws_mon.cell(r, 21, f'=IF(B{r}="","",IF(COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"SÍ*")>=1,"SÍ (65.5%)","NO"))')
        ws_mon.cell(r, 22, f'=IF(B{r}="","",IF(AND(R{r}="SI",LEFT(S{r},2)="SI",T{r}>=1),"APROBADA_A_PRE_EXPLOSION",IF(AND(E{r}>=1,T{r}=0),"DESCARTADA_MALEZA","RETENER_EN_CAZADOR")))')
        for c_i in range(18, 23):
            cell = ws_mon.cell(r, c_i)
            cell.font = FONT_BOLD if c_i in (21, 22) else FONT_BODY
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")

    ws6 = wb["6_FILTRO_POTENCIAL_VERDE"] if "6_FILTRO_POTENCIAL_VERDE" in wb.sheetnames else wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")
    ws6.merge_cells("A1:F1")
    ws6.merge_cells("A2:F2")
    ws6["A1"] = "CENTRAL CRIPTO TOTAL • EMBUDO EXCLUYENTE 6 LEYES (100% PARTICIONADO)"
    ws6["A2"] = "Partición mutuamente excluyente sobre VERDE TOTAL (Suma Pasos 2 a 6 = 100,0%)"
    for r_b in (1, 2):
        for c_b in range(1, 7):
            ws6.cell(r_b, c_b).fill = HDR_FILL if r_b == 1 else SUBHDR_FILL
    ws6["A1"].font, ws6["A2"].font = FONT_TITLE, FONT_SUB
    for c_i, h_t in enumerate(["ETAPA DEL EMBUDO EXCLUYENTE", "SEÑALES", "% DEL UNIVERSO", "REBOTE >= +8% (REAL)", "BENCHMARK AUDITORÍA", "DESTINO OPERATIVO"], 1):
        c = ws6.cell(4, c_i, h_t)
        c.font, c.fill, c.border = FONT_HDR, HDR_FILL, BORDER

    filas6 = [
        ["1. VERDE TOTAL (Universo Bruto 100%)", f'=COUNTIF(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE")', "=IF(B5=0,0,B5/B5)", f'=IF(B5=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B5)', BENCHMARK_CONVERSION["VERDE_INICIAL_TODAS"] / 100.0, "Universo bruto detectado en Verde", ACCENT_FILL],
        ["2. PASO 1 • DESCARTADA_MALEZA", f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"DESCARTADA_MALEZA")', "=IF(B5=0,0,B6/B5)", f'=IF(B6=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"DESCARTADA_MALEZA",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B6)', BENCHMARK_CONVERSION["APARICION_SOLA_1"] / 100.0, "Bloqueada de raíz por Ley 1", RED_SOFT],
        ["3. PASO 2 • RETENER (Sin Escalada/Conf)", f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"NO")', "=IF(B5=0,0,B7/B5)", f'=IF(B7=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"NO",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B7)', BENCHMARK_CONVERSION["SIN_ESCALADA_NO"] / 100.0, "En espera de recurrencia o escalada", AMBER_SOFT],
        ["4. PASO 3 • CONFLUENCIA PRE-EXP", f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"SÍ*")', "=IF(B5=0,0,B8/B5)", f'=IF(B8=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"SÍ*",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B8)', BENCHMARK_CONVERSION["CONFLUENCIA_CAZADOR_PRE"] / 100.0, "Detectada en ambos radares", BLUE_SOFT],
        ["5. PASO 4 • ESCALADA EN CURSO", f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"<>NO (SOLO VERDE)")', "=IF(B5=0,0,B9/B5)", f'=IF(B9=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"<>NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B9)', BENCHMARK_CONVERSION["ESCALADA_COLOR_SI"] / 100.0, "Momentum iniciado; falta completar pase", AMBER_SOFT],
        ["6. PASO 5 • APROBADA_A_PRE_EXPLOSION", f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"APROBADA_A_PRE_EXPLOSION")', "=IF(B5=0,0,B10/B5)", f'=IF(B10=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"APROBADA_A_PRE_EXPLOSION",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B10)', BENCHMARK_CONVERSION["RECURRENCIA_3_MAS_ESCALADA"] / 100.0, "Filtro Elite Final", GREEN_SOFT],
        ["TOTAL CONTROL EMBUDO (Pasos 2 a 6)", "=SUM(B6:B10)", "=SUM(C6:C10)", f'=IF(B11=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B11)', BENCHMARK_CONVERSION["VERDE_INICIAL_TODAS"] / 100.0, "Suma exacta = 100,0%", ACCENT_FILL],
    ]
    for idx, (lbl, f_cnt, f_pct, f_win, bench_val, dest, fl) in enumerate(filas6):
        rn = 5 + idx
        for c_i, val in enumerate([lbl, f_cnt, f_pct, f_win, bench_val, dest], 1):
            cell = ws6.cell(rn, c_i, val)
            cell.font = FONT_BOLD if (c_i in (1, 4, 5) or rn == 11) else FONT_BODY
            cell.fill = fl
            cell.border = BORDER
            if c_i == 2:
                cell.number_format = "#,##0"
            elif c_i in (3, 4, 5):
                cell.number_format = "0.0%"


def _autoajustar_columnas_excel(wb):
    for ws in wb.worksheets:
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = 12
            for cell in col[:80]:
                val = str(cell.value or "")
                if not val.startswith("="):
                    max_len = max(max_len, min(48, len(val) + 3))
            ws.column_dimensions[col_letter].width = max_len


def _recalcular_cache_excel(filepath):
    if not filepath or not os.path.exists(filepath):
        return
    soffice_bin = shutil.which("libreoffice") or shutil.which("soffice")
    if not soffice_bin:
        return
    tmp_dir = f"_tmp_calc_{int(time.time())}"
    try:
        os.makedirs(tmp_dir, exist_ok=True)
        subprocess.run([soffice_bin, "--headless", "--convert-to", "xlsx", "--outdir", tmp_dir, filepath], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=45, check=False)
        recalc_path = os.path.join(tmp_dir, os.path.basename(filepath))
        if os.path.exists(recalc_path) and os.path.getsize(recalc_path) > 0:
            shutil.move(recalc_path, filepath)
    except Exception as e:
        log.warning(f"Aviso recálculo caché Excel: {e}")
    finally:
        if os.path.exists(tmp_dir):
            shutil.rmtree(tmp_dir, ignore_errors=True)


def paso_7_generar_excel_tactico(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 7/8] Generando y recalculando Excel táctico...")

    hist_comp = ctx["hist_comp"]
    reporte_ia = ctx["reporte_ia"]
    base_source = next((c for c in [EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE, PRECISION_V3_FILE] if c and os.path.exists(c)), None)
    required_sheets = {"1_RESUMEN_MENSUAL_IA", "2_RADAR_ACTIVO_IA", "3_REGISTRO_MAESTRO", "4_RANKING_MONEDAS", "5_AUDITORIA_SETUPS"}
    wb = openpyxl.load_workbook(base_source) if (base_source and required_sheets.issubset(set(openpyxl.load_workbook(base_source, read_only=True).sheetnames))) else _crear_libro_base_desde_cero()

    ws_res, ws_rad, ws_reg, ws_mon, ws_aud = wb["1_RESUMEN_MENSUAL_IA"], wb["2_RADAR_ACTIVO_IA"], wb["3_REGISTRO_MAESTRO"], wb["4_RANKING_MONEDAS"], wb["5_AUDITORIA_SETUPS"]

    act_list = reporte_ia.get("senales_activas_evaluadas", [])
    ws_rad["A2"] = f"Diagnóstico Global IA ({reporte_ia.get('actualizado_art', '')}): {reporte_ia.get('diagnostico_global', '')}"
    for idx in range(max(45, ws_rad.max_row - 4)):
        r = 5 + idx
        if idx < len(act_list):
            a = act_list[idx]
            ws_rad.cell(r, 1).value = a["ticker"]
            ws_rad.cell(r, 2).value = a["etapa_actual"]
            ws_rad.cell(r, 3, round(float(a["blindaje_pct"]) / 100.0, 4)).number_format = "0.0%"
            ws_rad.cell(r, 4, float(a["precio_inicio"])).number_format = "$#,##0.00000"
            ws_rad.cell(r, 5, float(a["precio_actual"])).number_format = "$#,##0.00000"
            ws_rad.cell(r, 6, f"=IF(D{r}>0,(E{r}-D{r})/D{r},0)").number_format = "+0.00%;-0.00%;0.00%"
            ws_rad.cell(r, 7).value = a["estructura_1d"]
            ws_rad.cell(r, 8).value = a.get("etiqueta_tiempo") or a.get("ventana_dias") or a["fib_tag"]
            ws_rad.cell(r, 9, round(float(a["stop_sugerido_pct"]) / 100.0, 4)).number_format = "0.0%"
            ws_rad.cell(r, 10).value = a["accion_matriz"]
            ws_rad.cell(r, 11).value = a["dictamen_ia"]
        else:
            for c_i in range(1, 12):
                ws_rad.cell(r, c_i).value = None

    existing_by_key, last_used_row = {}, 4
    for r in range(5, ws_reg.max_row + 1):
        fec, mon = ws_reg.cell(r, 2).value, ws_reg.cell(r, 6).value
        if fec and mon:
            fec_dt = _parsear_fecha_excel(fec)
            ws_reg.cell(r, 2).value = fec_dt
            ws_reg.cell(r, 2).number_format = "dd/mm/yyyy"
            existing_by_key[(fec_dt.strftime("%Y-%m-%d"), str(mon).strip().upper())] = r
            if r > last_used_row:
                last_used_row = r

    next_row = last_used_row + 1
    hora_actual = ahora_art().strftime("%H:%M")
    registros_ord = sorted(hist_comp.values(), key=lambda x: (_parsear_fecha_excel(x.get("fecha_deteccion", ahora_art().strftime("%Y-%m-%d"))).strftime("%Y-%m-%d"), x.get("etapa_max", 1)))

    for reg in registros_ord:
        fecha = str(reg.get("fecha_deteccion") or ahora_art().strftime("%Y-%m-%d"))[:10].strip()
        moneda = str(reg.get("ticker") or (reg.get("symbol", "")[:-4] if str(reg.get("symbol", "")).endswith("USDT") else reg.get("symbol", ""))).strip().upper()
        if not moneda or not fecha:
            continue
        fecha_dt = _parsear_fecha_excel(fecha)
        key = (fecha_dt.strftime("%Y-%m-%d"), moneda)
        p_ini = float(reg.get("precio_inicio") or 0.0)
        p_act = float(reg.get("precio_actual") or p_ini)
        p_max = float(reg.get("precio_max") or max(p_ini, p_act))
        max_dd = round(float(reg.get("max_dd_pct") or 0.0) / 100.0, 4)
        t_pico = float(reg.get("tiempo_pico_h") or 0.0)
        ret_24h = round(float(reg["ret_24h_pct"]) / 100.0, 4) if reg.get("ret_24h_pct") is not None else None
        ret_48h = round(float(reg["ret_48h_pct"]) / 100.0, 4) if reg.get("ret_48h_pct") is not None else None
        cat = _map_etapa_a_cat(reg.get("etiqueta_etapa", ""))
        etapa_lbl = str(reg.get("etiqueta_etapa") or f"{reg.get('etapa_max', 1)}⭐")
        res_aud = str(reg.get("resultado_real") or "EN_MADURACION (<=3d)")
        conf_txt = f"SÍ ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)" if reg.get("en_confluencia") else "NO"

        if key in existing_by_key:
            r = existing_by_key[key]
            if p_max > 0 and (ws_reg.cell(r, 14).value is None or float(ws_reg.cell(r, 14).value) < p_max):
                ws_reg.cell(r, 14).value = p_max
            if cat == "ROJA" or ws_reg.cell(r, 7).value is None:
                ws_reg.cell(r, 7).value = cat
            if res_aud and not str(ws_reg.cell(r, 24).value or "").strip():
                ws_reg.cell(r, 24).value = res_aud
            ws_reg.cell(r, 35).value = conf_txt
        else:
            r = next_row
            next_row += 1
            existing_by_key[key] = r
            for c_style in range(1, 28):
                src_c, dst_c = ws_reg.cell(5, c_style), ws_reg.cell(r, c_style)
                if src_c.has_style and r > 5:
                    dst_c.font = copy.copy(src_c.font)
                    dst_c.alignment = copy.copy(src_c.alignment)
                    dst_c.border = copy.copy(src_c.border)
                    dst_c.number_format = src_c.number_format
            ws_reg.cell(r, 1).value = f'=IF(F{r}="","",ROW()-4)'
            ws_reg.cell(r, 2, fecha_dt).number_format = "dd/mm/yyyy"
            ws_reg.cell(r, 3).value = f'=IF(B{r}="","",IF(ISNUMBER(B{r}),TEXT(B{r},"yyyy-mm"),IF(MID(B{r},3,1)="/",RIGHT(B{r},4)&"-"&MID(B{r},4,2),LEFT(B{r},7))))'
            ws_reg.cell(r, 4).value = f'=IF(C{r}="","",C{r}&" • "&CHOOSE(VALUE(RIGHT(C{r},2)),"Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"))'
            ws_reg.cell(r, 5).value = hora_actual
            ws_reg.cell(r, 6).value = moneda
            ws_reg.cell(r, 7).value = cat
            ws_reg.cell(r, 8).value = etapa_lbl
            ws_reg.cell(r, 9).value = p_ini if p_ini > 0 else None
            ws_reg.cell(r, 10).value = 0.0
            ws_reg.cell(r, 11).value = reg.get("vol_surge")
            ws_reg.cell(r, 12).value = reg.get("probabilidad")
            ws_reg.cell(r, 13).value = "LATERAL"
            ws_reg.cell(r, 14).value = p_max if p_max > 0 else None
            ws_reg.cell(r, 15).value = f'=IF(AND(ISNUMBER(I{r}),ISNUMBER(N{r}),I{r}>0),(N{r}-I{r})/I{r},"")'
            ws_reg.cell(r, 16).value = max_dd
            ws_reg.cell(r, 17).value = t_pico
            ws_reg.cell(r, 18).value = "SUBIÓ PRIMERO" if p_max > p_ini and max_dd > -0.01 else "LATERAL"
            ws_reg.cell(r, 19).value = ret_24h
            ws_reg.cell(r, 20).value = ret_48h
            ws_reg.cell(r, 21).value = reg.get("estructura_1d")
            ws_reg.cell(r, 22).value = reg.get("fib_tag")
            ws_reg.cell(r, 23).value = reg.get("rsi_1h")
            ws_reg.cell(r, 24).value = res_aud
            ws_reg.cell(r, 25).value = "SÍ (Pre-Exp)" if cat == "ROJA" else "NO"
            ws_reg.cell(r, 26).value = "NO"
            ws_reg.cell(r, 27).value = "Central Cripto Total"
            ws_reg.cell(r, 35).value = conf_txt

    counts = Counter(k[1] for k in existing_by_key.keys())
    ranked_coins = sorted(counts.keys(), key=lambda c: (-counts[c], c))
    for idx in range(500):
        ws_mon.cell(5 + idx, 2).value = ranked_coins[idx] if idx < len(ranked_coins) else None

    _aplicar_formulas_leyes_excel(wb)

    filas_set = reporte_ia.get("auditoria_por_etapa", []) + reporte_ia.get("auditoria_por_estructura", [])
    for idx, st in enumerate(filas_set[:6]):
        r = 6 + idx
        ws_aud.cell(r, 1).value = st["categoria"]
        ws_aud.cell(r, 2).value = int(st["cantidad"])
        ws_aud.cell(r, 3).value = int(st["aciertos_6pct"])
        ws_aud.cell(r, 4).value = f"=IF(B{r}>0,C{r}/B{r},0)"
        ws_aud.cell(r, 5).value = round(float(st["max_gain_prom_pct"]) / 100.0, 4)
        ws_aud.cell(r, 6).value = round(float(st["dd_previo_mediano_pct"]) / 100.0, 4)
        ws_aud.cell(r, 7).value = round(float(st["stop_optimo_pct"]) / 100.0, 4)

    _autoajustar_columnas_excel(wb)
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.save(EXCEL_TACTICO_FILE)
    _recalcular_cache_excel(EXCEL_TACTICO_FILE)
    if MAESTRO_BASE_FILE and MAESTRO_BASE_FILE != EXCEL_TACTICO_FILE:
        shutil.copy2(EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE)
    ctx["excel_path"] = EXCEL_TACTICO_FILE
    return ctx


def _dividir_mensaje_telegram(texto: str, limite: int = 4000) -> list:
    texto = texto.strip()
    if len(texto) <= limite:
        return [texto]
    partes, bloque_act = [], ""
    for parrafo in texto.split("\n\n"):
        if len(bloque_act) + len(parrafo) + 2 <= limite:
            bloque_act = f"{bloque_act}\n\n{parrafo}".strip()
        else:
            if bloque_act:
                partes.append(bloque_act)
            bloque_act = parrafo[:limite]
    if bloque_act:
        partes.append(bloque_act)
    return partes


def enviar_texto_telegram(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    for trozo in _dividir_mensaje_telegram(texto):
        payload = {"chat_id": TELEGRAM_CHAT_ID, "text": trozo, "parse_mode": "HTML", "disable_web_page_preview": True}
        if tid:
            payload["message_thread_id"] = tid
        try:
            r = requests.post(url, json=payload, timeout=15).json()
            if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
                payload.pop("message_thread_id", None)
                requests.post(url, json=payload, timeout=15)
        except Exception as e:
            log.warning(f"Error Telegram: {e}")
        time.sleep(0.5)


def enviar_telegram_documento(doc_path: str, caption_text: str) -> bool:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(doc_path):
        return False
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    payload = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption_text[:1020], "parse_mode": "HTML"}
    if TELEGRAM_TOPIC_ID.isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        with open(doc_path, "rb") as doc:
            res = requests.post(url, data=payload, files={"document": doc}, timeout=45).json()
            if not res.get("ok") and "thread not found" in str(res.get("description", "")).lower():
                payload.pop("message_thread_id", None)
                doc.seek(0)
                res = requests.post(url, data=payload, files={"document": doc}, timeout=45).json()
            return bool(res.get("ok"))
    except Exception as e:
        log.error(f"Error enviando documento Telegram: {e}")
        return False


def generar_grafico_tema(items: list, titulo: str, color: str, filename: str, dt_art: datetime) -> str:
    ordenados = sorted(items, key=lambda x: x["pct_24h"])
    sims = [i["base_asset"] for i in ordenados]
    cambios = [i["pct_24h"] for i in ordenados]
    max_abs = max([abs(c) for c in cambios] + [1.0])

    fig, ax = plt.subplots(figsize=(8, 4.5), facecolor="#0b132b")
    ax.set_facecolor("#0b132b")
    bars = ax.bar(sims, cambios, color=color, width=0.5, zorder=3)
    ax.axhline(0, color="#334155", linewidth=1.0, zorder=2)
    ax.grid(True, color="#1e293b", linewidth=0.8, zorder=1)
    for s in ["top", "right", "left", "bottom"]:
        ax.spines[s].set_visible(False)
    ax.tick_params(left=False, labelleft=False, bottom=False)
    ax.tick_params(axis="x", colors="white", labelsize=10)

    min_y, max_y = min(cambios + [0.0]), max(cambios + [0.0])
    margen = max_abs * 0.35
    ax.set_ylim(min_y - (margen if min_y < 0 else max_abs * 0.08), max_y + (margen if max_y > 0 else max_abs * 0.08))

    for bar, sim, c in zip(bars, sims, cambios):
        yv, xv = bar.get_height(), bar.get_x() + bar.get_width() / 2.0
        signo = 1 if yv >= 0 else -1
        pos_circulo = yv + signo * (max_abs * 0.09)
        pos_texto = yv + signo * (max_abs * 0.21)
        ax.text(xv, pos_texto, f"{c:+.2f}%", ha="center", va="bottom" if yv >= 0 else "top", color=color, fontweight="bold", fontsize=9)
        ax.plot(xv, pos_circulo, marker="o", markersize=18, markerfacecolor="#0f172a", markeredgecolor=color, markeredgewidth=1.5, zorder=4)
        ax.text(xv, pos_circulo, sim[:5] if re.match(r"^[A-Z0-9]+$", sim) else sim[:2], ha="center", va="center", color="white", fontsize=7, fontweight="bold", zorder=5)

    plt.title(titulo, loc="left", color="#ffab00", fontsize=12, fontweight="bold", pad=12)
    ax.text(0.0, 1.02, f"Fecha: {dt_art.strftime('%Y-%m-%d %H:%M ART')}", transform=ax.transAxes, color="#94a3b8", fontsize=8)
    plt.tight_layout()
    plt.savefig(filename, dpi=300, facecolor=fig.get_facecolor())
    plt.close()
    return filename


def generar_barra_progreso(cambio: float, tipo_bloque: str = "", item=None) -> str:
    if tipo_bloque == "acumulacion_24h":
        vol = (item or {}).get("vol_mercado_f", 0)
        if vol >= 1_000_000_000: return "🟨🟨🟨🟨🟨"
        if vol >= 500_000_000:   return "🟨🟨🟨🟨⬜"
        if vol >= 250_000_000:   return "🟨🟨🟨⬜⬜"
        if vol >= 100_000_000:   return "🟨🟨⬜⬜⬜"
        return "🟨⬜⬜⬜⬜"
    if tipo_bloque == "silenciosa":
        fv = (item or {}).get("factor_vol", 1.3)
        if fv >= 4.2: return "💎💎💎💎💎"
        if fv >= 2.8: return "💎💎💎💎⬜"
        if fv >= 1.8: return "💎💎💎⬜⬜"
        return "💎💎⬜⬜⬜"
    if cambio >= 18:   return "🟢🟢🟢🟢🟢"
    if cambio >= 10:   return "🟢🟢🟢🟢⬜"
    if cambio >= 5:    return "🟢🟢🟢⬜⬜"
    if cambio >= 2:    return "🟢🟢⬜⬜⬜"
    if cambio > 0:     return "🟢⬜⬜⬜⬜"
    if cambio == 0:    return "⬜⬜⬜⬜⬜"
    if cambio > -2:    return "🟥⬜⬜⬜⬜"
    if cambio > -5.5:  return "🟥🟥⬜⬜⬜"
    if cambio > -7.5:  return "🟥🟥🟥⬜⬜"
    if cambio > -10:   return "🟥🟥🟥🟥⬜"
    return "🟥🟥🟥🟥🟥"


def enviar_foto_y_detalle(image_path: str, texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    cabe = len(texto) <= 1020
    for _ in range(3):
        try:
            pf = {"chat_id": TELEGRAM_CHAT_ID}
            if tid:
                pf["message_thread_id"] = tid
            if cabe:
                pf.update({"caption": texto, "parse_mode": "HTML"})
            with open(image_path, "rb") as ph:
                res = requests.post(f"{url}/sendPhoto", data=pf, files={"photo": ph}, timeout=20).json()
                if not res.get("ok") and "thread not found" in str(res.get("description", "")).lower():
                    pf.pop("message_thread_id", None)
                    ph.seek(0)
                    res = requests.post(f"{url}/sendPhoto", data=pf, files={"photo": ph}, timeout=20).json()
            if res.get("ok"):
                if not cabe:
                    enviar_texto_telegram(texto)
                return
        except Exception as e:
            log.warning(f"Error envío foto Telegram: {e}")
        time.sleep(3)


def procesar_bloque_mercado(num: int, titulo: str, icono: str, items: list, color: str, fname: str, dt_art: datetime, tipo: str = "") -> None:
    if not items:
        return
    generar_grafico_tema(items, f"{icono} {titulo.upper()} • Ranking 24h", color, fname, dt_art)
    txt = (
        f"🧠 <b>CENTRAL CRIPTO TOTAL ({num}/5)</b>\n"
        f"{icono} <b>{num}. {html.escape(titulo.upper())}</b>\n"
        f"📅 Fecha: <code>{dt_art.strftime('%Y-%m-%d %H:%M ART')}</code>\n\n"
    )
    for it in items:
        sim, c = it["base_asset"], it["pct_24h"]
        uid = int(time.time() * 1000) + random.randint(1, 99999)
        u_ia = f"{BASE_URL_NETLIFY}/?coin={sim}&price={it['lastPrice_f']}&change={c:.2f}&high={it['highPrice_f']}&low={it['lowPrice_f']}&v={sim}_{uid}"
        u_tr = f"https://www.binance.com/es/trade/{sim}_USDT"
        extra = ""
        if tipo == "silenciosa":
            extra = f" <i>[IA Gemini • Presión x{it.get('factor_vol', 1.3):.1f}]</i>"
        elif tipo == "perdedora":
            pos_pct = int(it.get("pos_rango", 0.5) * 100)
            extra = (
                f" <i>[{it.get('estado_perdedora', 'CAÍDA')} • Rango {pos_pct}% • "
                f"{it.get('accion_conjunta', '')} • Rep {it.get('rep_efectiva', 1)}]</i>"
            )
        barra = generar_barra_progreso(c, tipo, it)
        txt += (
            f"• <b>{sim}</b> | Base: <code>{formatear_precio(it['base_24h_f'])}</code> "
            f"➔ Actual: <code>{formatear_precio(it['lastPrice_f'])}</code> | <b>{c:+.2f}%</b>\n"
            f"{barra}{extra}\n"
            f"└ <a href=\"{html.escape(u_ia)}\">📊 Resumen IA</a> | <a href=\"{html.escape(u_tr)}\">🔶 Tradear</a>\n\n"
        )
    enviar_foto_y_detalle(fname, txt.strip())
    if os.path.exists(fname):
        try:
            os.remove(fname)
        except Exception:
            pass
    time.sleep(1.5)


def paso_8_notificar_telegram_y_excel(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        log.error("ERROR: Sin datos de Binance.")
        return ctx

    log.info("[PASO 8/8] Enviando bloques, perdedoras en conjunto, ranking IA y Excel...")
    dt_art = ctx["dt_art"]
    bm = ctx["bloques_mercado"]
    reporte_ia = ctx["reporte_ia"]

    procesar_bloque_mercado(1, "TOP 7 GANADORAS", "🚀", bm["ganadoras"], "#00c853", "grafico_ganadoras.png", dt_art)
    procesar_bloque_mercado(2, "TOP 7 PERDEDORAS (FILTRO PISO vs CAÍDA)", "📉", bm["perdedoras"], "#f6465d", "grafico_perdedoras.png", dt_art, "perdedora")
    procesar_bloque_mercado(3, "TOP 7 ACUMULACION 24H", "💎", bm["acum_24h"], "#ffab00", "grafico_acumulacion_24h.png", dt_art, "acumulacion_24h")
    procesar_bloque_mercado(4, "TOP 7 ACUMULACION SILENCIOSA (IA)", "🕵️‍♂️", bm["silenciosa"], "#00bcd4", "grafico_silenciosa.png", dt_art, "silenciosa")
    procesar_bloque_mercado(5, "TUS 5 FAVORITAS", "⭐", bm["favoritas"], "#3861fb", "grafico_favoritas.png", dt_art)

    for al in ctx.get("alertas_posta", []):
        enviar_texto_telegram(
            f"🚨 <b>POSTA ETAPA {al['etapa']} • {al['base']}</b>\n"
            f"💰 Actual: <code>{formatear_precio(al['p_act'])}</code> (<b>{al['var_seq']:+.2f}%</b>)\n"
            f"⏱️ <b>{al.get('ventana_tiempo', '2-4 días')}</b> | <i>{html.escape(al.get('motivo', ''))}</i>"
        )
        time.sleep(1)

    prio_list = reporte_ia.get("ranking_prioridad_etapa2", [])
    seg_list = reporte_ia.get("seguimiento_verde_amarillo", [])
    msg_ia = (
        f"🧠 <b>RESUMEN CONJUNTO IA + PERDEDORAS</b>\n"
        f"📅 <code>{dt_art.strftime('%Y-%m-%d %H:%M ART')}</code>\n"
        f"<i>{html.escape(reporte_ia.get('diagnostico_global', ''))}</i>\n\n"
        f"🏆 <b>Prioridad Etapa 2:</b> {', '.join(x['ticker'] for x in prio_list) or 'Ninguna hoy'}\n"
        f"📋 <b>Seguimiento Verde/Amarillo:</b> {', '.join(x['ticker'] for x in seg_list[:6]) or 'Ninguna'}\n"
    )
    enviar_texto_telegram(msg_ia)

    hoy_str = dt_art.strftime("%Y-%m-%d")
    es_manual = (os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch")
    es_cierre = (dt_art.hour == 23 and dt_art.minute >= 30 and ctx["hist"].get("ultimo_envio_excel") != hoy_str)
    if es_cierre or es_manual:
        cap_xls = (
            f"📊 <b>Central Cripto Total • Excel Consolidado ({hoy_str}):</b> "
            f"{reporte_ia['total_senales_historicas']} señales | "
            f"Stop óptimo: <code>{reporte_ia['stop_optimo_sugerido_pct']}%</code>."
        )
        if enviar_telegram_documento(ctx.get("excel_path", EXCEL_TACTICO_FILE), cap_xls) and not es_manual:
            ctx["hist"]["ultimo_envio_excel"] = hoy_str
            guardar_historial(ctx["hist"])

    return ctx


# ==============================================================================
# 9. EJECUTOR EN CADENA
# ==============================================================================
def ejecutar_cadena(pipeline: list, dt_art: datetime) -> dict:
    estado = {"dt_art": dt_art}
    for paso in pipeline:
        estado = paso(estado)
        if not estado.get("mercado_ok", True):
            break
    return estado


def main():
    dt_art = ahora_art()
    log.info(f"Iniciando cadena CENTRAL CRIPTO TOTAL ({dt_art.strftime('%H:%M:%S')} ART)...")
    pipeline = [
        paso_1_cargar_estado_y_confluencia,
        paso_2_obtener_mercado_binance,
        paso_3_preparar_bloques_y_perdedoras,
        paso_4_ejecutar_posta_en_conjunto,
        paso_5_consolidar_historial_klines,
        paso_6_asistente_ia_y_prioridad,
        paso_7_generar_excel_tactico,
        paso_8_notificar_telegram_y_excel,
    ]
    ejecutar_cadena(pipeline, dt_art)
    log.info("Cadena Central Cripto Total finalizada.")


if __name__ == "__main__":
    main()
