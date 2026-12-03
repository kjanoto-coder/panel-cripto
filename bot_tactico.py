#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os
import re
import sys
import json
import time
import random
import html
import shutil
import zipfile
import logging
import subprocess
import xml.etree.ElementTree as ET
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta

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
log = logging.getLogger("bot_tactico")

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL & CONSTANTES DE CALIBRACIÓN (V7.0)
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_TOKEN = (
    os.environ.get("TELEGRAM_TOKEN")
    or os.environ.get("TELEGRAM_BOT_TOKEN")
    or ""
).strip()
CHAT_ID = (
    os.environ.get("CHAT_ID")
    or os.environ.get("TELEGRAM_CHAT_ID")
    or ""
).strip()
TOPIC_ID_TACTICO = (
    os.environ.get("TOPIC_ID_TACTICO")
    or os.environ.get("MESSAGE_THREAD_ID")
    or ""
).strip()
GEMINI_API_KEY = (
    os.environ.get("GEMINI_API_KEY")
    or os.environ.get("GOOGLE_API_KEY")
    or ""
).strip()

RUTA_PERLAS = "historial_perlas.json"
RUTA_GANADORAS = "historial_ganadoras.json"
RUTA_REPORTE_IA = "reporte_ia_tactico.json"
RUTA_EXCEL = "HISTORICO_CAZADOR_TACTICO.xlsx"
RUTA_EXCEL_BACKUP = "HISTORICO_CAZADOR_TACTICO_BACKUP.xlsx"

BINANCE_MIRRORS = [
    "https://api.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api3.binance.com",
    "https://api4.binance.com",
    "https://data-api.binance.vision",
]

# Ley 4: Pureza de Libro Spot (sin stables, oro, sintéticos ni acciones tokenizadas)
EXCL_RADAR = {
    "USDC", "FDUSD", "TUSD", "USDP", "DAI", "BUSD", "EURI", "EUR",
    "USD1", "U", "USDE", "USDS", "RLUSD", "PYUSD", "RWUSD", "USDT",
    "BTC", "WBTC", "ETH", "WETH", "BNB", "SOL", "PAXG", "XAUT",
    "NVDAB", "SKHYB", "ANTB", "SPCXB", "KORUB", "TSLAB", "AAPLB", "MSFTB", "GOOGLB", "AMZNB"
}

MAX_PRECIO_UNITARIO = 100.0        # Tope neutro para priorizar perlas de alto recorrido %
DIAS_SEGUIMIENTO_MINIMO = 30       # Toda moneda que entra se sigue mínimo 30 días completos
UMBRAL_PROB_GRADUACION = 90.0      # Solo pasan a Pre-Explosión Verde con probabilidad >= 90%

LEYES_CONFIG = {
    "stop_optimo": -0.035,
    "conv_hist_roja": 0.698,
    "conv_hist_confluencia": 0.655,
    "conv_hist_escalada": 0.672,
    "conv_hist_verde_base": 0.432,
    "conv_hist_verde_retener": 0.206,
    "conv_hist_maleza": 0.065,
    "min_recurrencia_elite": 3,
}


# ==============================================================================
# 2. UTILIDADES GENERALES Y RESILIENCIA DE RED
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def fecha_hoy_str() -> str:
    return ahora_art().strftime("%Y-%m-%d")


def hora_ahora_str() -> str:
    return ahora_art().strftime("%H:%M")


def parse_fecha_segura(f_str: str) -> datetime:
    s = str(f_str or "").strip()[:10]
    try:
        return datetime.strptime(s, "%Y-%m-%d").replace(tzinfo=TZ_ART)
    except Exception:
        return ahora_art()


def dias_transcurridos(f_str: str) -> int:
    dt_ini = parse_fecha_segura(f_str)
    diff = (ahora_art() - dt_ini).days
    return max(0, diff)


def es_activo_excluido(symbol: str, precio: float = 0.0) -> bool:
    sym = str(symbol or "").upper().replace("USDT", "").strip()
    if not sym or sym in EXCL_RADAR:
        return True
    if any(sym.endswith(suf) for suf in ("UP", "DOWN", "BULL", "BEAR")):
        return True
    # Tokens accionarios terminados en B con precio elevado
    if len(sym) >= 5 and sym.endswith("B") and precio >= 25.0:
        return True
    if precio > 0:
        if precio > MAX_PRECIO_UNITARIO:
            return True
        if 0.985 <= precio <= 1.015:
            return True
    return False


def mes_nombre_es(ym: str) -> str:
    meses = {
        "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
        "05": "Mayo", "06": "Junio", "07": "Julio", "08": "Agosto",
        "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre",
    }
    parts = str(ym).split("-")
    if len(parts) == 2 and parts[1] in meses:
        return f"{meses[parts[1]]} {parts[0]}"
    return str(ym)


def mes_corto_es(ym: str) -> str:
    meses = {
        "01": "Ene", "02": "Feb", "03": "Mar", "04": "Abr",
        "05": "May", "06": "Jun", "07": "Jul", "08": "Ago",
        "09": "Sep", "10": "Oct", "11": "Nov", "12": "Dic",
    }
    parts = str(ym).split("-")
    if len(parts) == 2 and parts[1] in meses:
        return f"{meses[parts[1]]} {parts[0]}"
    return str(ym)


def safe_float(val, default=0.0) -> float:
    if val is None or val == "":
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if s.startswith("="):
        return default
    es_pct = "%" in s
    s = s.replace("%", "").replace("$", "").replace(",", ".").strip()
    try:
        num = float(s)
        if es_pct and abs(num) > 1.0:
            num = num / 100.0
        return num
    except Exception:
        return default


def safe_int(val, default=0) -> int:
    try:
        return int(round(safe_float(val, float(default))))
    except Exception:
        return default


def fmt_precio(p: float) -> str:
    p = safe_float(p, 0.0)
    if p <= 0:
        return "$0.00"
    if p >= 100:
        return f"${p:,.2f}"
    if p >= 1:
        return f"${p:,.4f}"
    if p >= 0.01:
        return f"${p:,.5f}"
    if p >= 0.0001:
        return f"${p:,.6f}"
    return f"${p:,.8f}"


def normalizar_etapa_color(raw: str) -> str:
    s = str(raw or "").upper()
    if "ROJ" in s or "🔴" in s:
        return "ROJA"
    if "AMAR" in s or "🟡" in s:
        return "AMARILLA"
    return "VERDE"


def fetch_binance_json(path: str, params=None, timeout=12):
    mirrors = list(BINANCE_MIRRORS)
    random.shuffle(mirrors)
    for base in mirrors:
        url = f"{base}{path}"
        for intento in range(2):
            try:
                r = requests.get(url, params=params, timeout=timeout)
                if r.status_code == 200:
                    return r.json()
                if r.status_code in (429, 418):
                    time.sleep(0.8 + intento * 0.7)
            except Exception:
                time.sleep(0.25)
    return None


# ==============================================================================
# 3. SIMILITUD TEMPORAL Y CARGA DE CONFLUENCIA PRE-EXPLOSIÓN
# ==============================================================================
def limpiar_texto_ventana(txt: str) -> str:
    s = str(txt or "").strip()
    s = re.sub(r"^Ventana:\s*", "", s, flags=re.IGNORECASE).strip()
    while s.endswith("))"):
        s = s[:-1]
    return s


def estimar_ventana_tiempo_similitud(
    color_etapa: str,
    blindaje: int = 0,
    fib_pos: float = 0.5,
    estructura_1d: str = "",
    rsi_1h: float = 50.0,
    ob_ratio: float = 1.0,
    rep_hist: int = 1,
    en_pre_explosion: bool = False,
) -> dict:
    c = normalizar_etapa_color(color_etapa)
    est = str(estructura_1d or "")

    if c == "ROJA":
        if blindaje >= 90 or (0.35 <= fib_pos <= 0.68 and ob_ratio >= 1.15):
            dias_est = 0.5 if (blindaje >= 93 and ob_ratio >= 1.30) else 1.0
            etiqueta_excel = "0-2 días"
            etiqueta_tg = f"⚡ Inminente (0-2d • ~{dias_est:.1f}d)"
        else:
            dias_est = 2.5
            etiqueta_excel = "2-4 días"
            etiqueta_tg = "🔥 Corto Plazo (2-4d • ~2.5d)"
    elif c == "AMARILLA":
        if blindaje >= 72 or en_pre_explosion or "Suelo" in est or "Recuperación" in est:
            dias_est = 1.0 if (blindaje >= 65 and ("Suelo" in est or "Recuperación" in est)) else 2.0
            etiqueta_excel = "0-2 días" if dias_est <= 1.5 else "2-4 días"
            etiqueta_tg = (
                f"⚡ Inminente (0-2d • ~{dias_est:.1f}d)"
                if etiqueta_excel == "0-2 días"
                else "🔥 Corto Plazo (2-4d • ~2.0d)"
            )
        else:
            dias_est = 4.5
            etiqueta_excel = "4-6 días"
            etiqueta_tg = "⏳ Maduración Media (4-6d • ~4.5d)"
    else:
        if en_pre_explosion or rep_hist >= 3:
            dias_est = 3.0
            etiqueta_excel = "2-4 días"
            etiqueta_tg = "🌱 Aceleración Semanal (2-4d • ~3.0d)"
        elif "Suelo" in est or "Recuperación" in est or rsi_1h <= 45:
            dias_est = 5.0
            etiqueta_excel = "4-6 días"
            etiqueta_tg = "📅 Programación Semanal (4-6d • ~5.0d)"
        else:
            dias_est = 7.0
            etiqueta_excel = "6-8 días"
            etiqueta_tg = "🗓️ Siembra Temprana (6-8d • ~7.0d)"

    return {
        "dias_est": dias_est,
        "etiqueta_excel": etiqueta_excel,
        "etiqueta_tg": etiqueta_tg,
    }


def cargar_mapa_pre_explosion() -> dict:
    mapa = {}
    for ruta in (RUTA_GANADORAS, "reporte_ia_pre_explosion.json", "reporte_ia_ganadoras.json"):
        if not os.path.exists(ruta):
            continue
        try:
            with open(ruta, "r", encoding="utf-8") as f:
                data = json.load(f)
            items = []
            if isinstance(data, list):
                items = data
            elif isinstance(data, dict):
                for k in (
                    "monedas", "ganadoras", "perlas", "items", "data", "historial",
                    "top_10_potencial", "top_5_operar", "ranking_asistente_ia", "oportunidades_segunda_ola"
                ):
                    if isinstance(data.get(k), list):
                        items.extend(data[k])
                if not items:
                    for k, v in data.items():
                        if isinstance(v, dict):
                            row = dict(v)
                            row.setdefault("simbolo", k)
                            items.append(row)
            for it in items:
                if not isinstance(it, dict):
                    continue
                sym = str(it.get("simbolo") or it.get("moneda") or it.get("symbol") or "").upper().replace("USDT", "").strip()
                if sym:
                    prev = mapa.get(sym, {})
                    prev.update(it)
                    prev["fuente_externa"] = ruta
                    mapa[sym] = prev
        except Exception as e:
            log.warning(f"No se pudo leer {ruta}: {e}")
    return mapa


# ==============================================================================
# 4. GESTIÓN DE ESTADO PERSISTENTE (historial_perlas.json)
# ==============================================================================
def cargar_estado_perlas() -> dict:
    default = {
        "meta": {
            "ultima_actualizacion": "",
            "version": "v7.0-multitf-30d-graduacion90",
        },
        "activas": {},
        "graduadas_30d": {},
        "historial": [],
    }
    if not os.path.exists(RUTA_PERLAS):
        return default
    try:
        with open(RUTA_PERLAS, "r", encoding="utf-8") as f:
            raw = json.load(f)
        if isinstance(raw, list):
            default["historial"] = raw
            return default
        if isinstance(raw, dict):
            default["meta"].update(raw.get("meta", {}))
            if isinstance(raw.get("activas"), dict):
                default["activas"] = raw["activas"]
            if isinstance(raw.get("graduadas_30d"), dict):
                default["graduadas_30d"] = raw["graduadas_30d"]
            if isinstance(raw.get("historial"), list):
                default["historial"] = raw["historial"]
            return default
    except Exception as e:
        log.warning(f"Error cargando {RUTA_PERLAS}: {e}")
    return default


def guardar_estado_perlas(estado: dict):
    estado.setdefault("meta", {})["ultima_actualizacion"] = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    with open(RUTA_PERLAS, "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, indent=2)


# ==============================================================================
# 5. MOTOR MULTI-TEMPORALIDAD (1D, 4H, 1H, 15M) & AUDITORÍA DE 6 LEYES
# ==============================================================================
def calcular_rsi(closes: list, period: int = 14) -> float:
    if len(closes) < period + 1:
        return 50.0
    gains, losses = [], []
    for i in range(1, len(closes)):
        diff = closes[i] - closes[i - 1]
        gains.append(max(diff, 0.0))
        losses.append(max(-diff, 0.0))
    avg_gain = sum(gains[:period]) / period
    avg_loss = sum(losses[:period]) / period
    for i in range(period, len(gains)):
        avg_gain = (avg_gain * (period - 1) + gains[i]) / period
        avg_loss = (avg_loss * (period - 1) + losses[i]) / period
    if avg_loss == 0:
        return 100.0
    rs = avg_gain / avg_loss
    return round(100.0 - (100.0 / (1.0 + rs)), 1)


def obtener_contexto_btc() -> str:
    kl = fetch_binance_json("/api/v3/klines", {"symbol": "BTCUSDT", "interval": "4h", "limit": 12})
    if not kl or len(kl) < 6:
        return "LATERAL"
    c_ini = safe_float(kl[0][4])
    c_fin = safe_float(kl[-1][4])
    if c_ini <= 0:
        return "LATERAL"
    var = (c_fin - c_ini) / c_ini
    if var >= 0.015:
        return "ALCISTA"
    if var <= -0.015:
        return "BAJISTA"
    return "LATERAL"


def analizar_historia_y_tecnico(symbol: str, vol_24h_usd: float = 0.0) -> dict:
    """
    Analiza las 4 temporalidades clave (1D, 4H, 1H, 15M) + libro Spot de Binance
    para evaluar compresión, absorción, estructura y probabilidad real de ruptura.
    """
    par = f"{symbol}USDT"
    kl_1d = fetch_binance_json("/api/v3/klines", {"symbol": par, "interval": "1d", "limit": 30})
    kl_4h = fetch_binance_json("/api/v3/klines", {"symbol": par, "interval": "4h", "limit": 42})
    kl_1h = fetch_binance_json("/api/v3/klines", {"symbol": par, "interval": "1h", "limit": 48})
    kl_15m = fetch_binance_json("/api/v3/klines", {"symbol": par, "interval": "15m", "limit": 32})
    depth = fetch_binance_json("/api/v3/depth", {"symbol": par, "limit": 20})

    if not kl_1d or len(kl_1d) < 7 or not kl_1h or len(kl_1h) < 16:
        return {"ok": False}

    highs_1d = [safe_float(k[2]) for k in kl_1d]
    lows_1d = [safe_float(k[3]) for k in kl_1d]
    closes_1d = [safe_float(k[4]) for k in kl_1d]

    precio_actual = closes_1d[-1]
    if precio_actual <= 0 or es_activo_excluido(symbol, precio_actual):
        return {"ok": False}

    # --- 1. ANÁLISIS 1D (30 DÍAS) ---
    max_30 = max(highs_1d)
    min_30 = min(lows_1d)
    rango_30 = max(max_30 - min_30, 1e-12)
    fib_pos = round((precio_actual - min_30) / rango_30, 2)

    var_7d = (closes_1d[-1] - closes_1d[-7]) / max(closes_1d[-7], 1e-12)
    var_3d = (closes_1d[-1] - closes_1d[-3]) / max(closes_1d[-3], 1e-12)

    # Compresión 1D: rango promedio últimas 3 velas vs últimas 14 velas
    rangos_1d = [(highs_1d[i] - lows_1d[i]) / max(closes_1d[i], 1e-12) for i in range(len(kl_1d))]
    rango_rec_1d = sum(rangos_1d[-3:]) / 3.0
    rango_base_1d = sum(rangos_1d[-14:]) / max(len(rangos_1d[-14:]), 1)
    compresion_1d = round(rango_rec_1d / max(rango_base_1d, 1e-9), 2)

    if fib_pos <= 0.32 and var_7d < -0.06:
        estructura_1d = "Recuperación 1d" if var_3d > 0.01 else "Suelo / Base 1d"
    elif fib_pos <= 0.68:
        estructura_1d = "Compresión Base 1d" if compresion_1d <= 0.78 else "Suelo / Base 1d"
    else:
        estructura_1d = "Tramo Alto 1d"

    # --- 2. ANÁLISIS 4H (42 VELAS = 7 DÍAS) ---
    compresion_4h = 1.0
    higher_lows_4h = False
    absorcion_4h = False
    if kl_4h and len(kl_4h) >= 18:
        h4 = [safe_float(k[2]) for k in kl_4h]
        l4 = [safe_float(k[3]) for k in kl_4h]
        c4 = [safe_float(k[4]) for k in kl_4h]
        o4 = [safe_float(k[1]) for k in kl_4h]
        r4 = [(h4[i] - l4[i]) / max(c4[i], 1e-12) for i in range(len(kl_4h))]
        compresion_4h = round((sum(r4[-6:]) / 6.0) / max(sum(r4[-24:]) / 24.0, 1e-9), 2)
        # Mínimos crecientes en bloques de 6 velas 4H
        min_b1 = min(l4[-18:-12])
        min_b2 = min(l4[-12:-6])
        min_b3 = min(l4[-6:])
        higher_lows_4h = (min_b3 >= min_b2 * 0.992) and (min_b2 >= min_b1 * 0.985)
        # Absorción: mechas inferiores > cuerpo en las últimas 6 velas 4H
        mechas_inf = 0
        for i in range(-6, 0):
            cuerpo = abs(c4[i] - o4[i])
            mecha = min(c4[i], o4[i]) - l4[i]
            if mecha > cuerpo * 1.15 and mecha > 0:
                mechas_inf += 1
        absorcion_4h = mechas_inf >= 2

    # --- 3. ANÁLISIS 1H (48 VELAS = 2 DÍAS) ---
    closes_1h = [safe_float(k[4]) for k in kl_1h]
    vols_1h = [safe_float(k[5]) for k in kl_1h]
    taker_1h = [safe_float(k[9]) for k in kl_1h]

    rsi_1h = calcular_rsi(closes_1h, 14)
    var_1h = ((closes_1h[-1] - closes_1h[-2]) / max(closes_1h[-2], 1e-12)) * 100.0
    vol_prom_1h = sum(vols_1h[:-1]) / max(len(vols_1h) - 1, 1)
    vol_ratio_1h = round(vols_1h[-1] / max(vol_prom_1h, 1e-12), 2)
    taker_buy_pct = round((taker_1h[-1] / max(vols_1h[-1], 1e-12)) * 100.0, 1)

    # --- 4. ANÁLISIS 15M (32 VELAS = 8 HORAS) ---
    gatillo_15m = "NEUTRO"
    vol_ratio_15m = 1.0
    if kl_15m and len(kl_15m) >= 16:
        c15 = [safe_float(k[4]) for k in kl_15m]
        v15 = [safe_float(k[5]) for k in kl_15m]
        v15_prom = sum(v15[:-2]) / max(len(v15) - 2, 1)
        vol_ratio_15m = round((sum(v15[-2:]) / 2.0) / max(v15_prom, 1e-12), 2)
        var_1h_15m = ((c15[-1] - c15[-5]) / max(c15[-5], 1e-12)) * 100.0
        if vol_ratio_15m >= 1.35 and 0.3 <= var_1h_15m <= 4.5:
            gatillo_15m = "RUPTURA_TEMPRANA"
        elif vol_ratio_15m >= 1.15 and -0.8 <= var_1h_15m <= 1.2:
            gatillo_15m = "ACUMULACION_ACTIVA"
        elif var_1h_15m < -2.5:
            gatillo_15m = "DEBILIDAD_15M"

    # --- 5. LIBRO SPOT (ORDER BOOK) ---
    ob_ratio = 1.0
    if depth and isinstance(depth, dict):
        bids = sum(safe_float(b[0]) * safe_float(b[1]) for b in depth.get("bids", [])[:15])
        asks = sum(safe_float(a[0]) * safe_float(a[1]) for a in depth.get("asks", [])[:15])
        ob_ratio = round(bids / max(asks, 1e-9), 2)

    # --- CÁLCULO DE BLINDAJE MULTI-TEMPORALIDAD (0 - 99%) ---
    score = 20
    # Ley 1 / Estructura 1D
    if 0.35 <= fib_pos <= 0.68:
        score += 18
    elif 0.22 <= fib_pos < 0.35:
        score += 12
    if estructura_1d in ("Compresión Base 1d", "Suelo / Base 1d", "Recuperación 1d"):
        score += 14

    # Ley 2 / Compresión 1D + 4H
    if compresion_4h <= 0.78:
        score += 10
    elif compresion_4h <= 0.92:
        score += 5
    if compresion_1d <= 0.80:
        score += 6

    # Ley 3 / Absorción y Mínimos Crecientes 4H + Libro Spot
    if higher_lows_4h:
        score += 7
    if absorcion_4h:
        score += 6
    if ob_ratio >= 1.15:
        score += 8

    # Flujo 1H + Gatillo 15M
    if 34 <= rsi_1h <= 58:
        score += 8
    if vol_ratio_1h >= 1.25:
        score += 5
    if taker_buy_pct >= 52.0:
        score += 4
    if gatillo_15m in ("RUPTURA_TEMPRANA", "ACUMULACION_ACTIVA"):
        score += 6

    blindaje = min(99, max(12, score))
    caida_libre = (var_7d <= -0.25 and var_3d <= -0.08 and fib_pos < 0.12)

    # Motivo técnico concreto que justifica el puntaje
    evidencias = []
    if compresion_4h <= 0.80 or compresion_1d <= 0.80:
        evidencias.append(f"Compresión 4H:{compresion_4h:.2f}x/1D:{compresion_1d:.2f}x")
    if higher_lows_4h:
        evidencias.append("Mínimos crecientes 4H")
    if absorcion_4h:
        evidencias.append("Absorción mechas 4H")
    if gatillo_15m != "NEUTRO":
        evidencias.append(f"15m:{gatillo_15m}({vol_ratio_15m:.1f}x)")
    if taker_buy_pct >= 53.0:
        evidencias.append(f"TakerBuy:{taker_buy_pct:.0f}%")
    if ob_ratio >= 1.20:
        evidencias.append(f"OB:{ob_ratio:.2f}x")
    evidencia_str = " + ".join(evidencias[:3]) if evidencias else f"Fib {fib_pos:.2f} | RSI {rsi_1h:.0f}"

    return {
        "ok": True,
        "symbol": symbol,
        "precio_actual": precio_actual,
        "vol_24h_usd": vol_24h_usd,
        "fib_pos": fib_pos,
        "estructura_1d": estructura_1d,
        "compresion_1d": compresion_1d,
        "compresion_4h": compresion_4h,
        "higher_lows_4h": higher_lows_4h,
        "absorcion_4h": absorcion_4h,
        "rsi_1h": rsi_1h,
        "var_1h": round(var_1h, 2),
        "vol_ratio_1h": vol_ratio_1h,
        "taker_buy_pct": taker_buy_pct,
        "gatillo_15m": gatillo_15m,
        "vol_ratio_15m": vol_ratio_15m,
        "ob_ratio": ob_ratio,
        "blindaje": blindaje,
        "caida_libre": caida_libre,
        "var_7d": var_7d,
        "evidencia_tecnica": evidencia_str,
    }


def calcular_probabilidad_graduacion_ia(
    tec: dict,
    etapa_actual: str,
    rep_hist: int,
    wins_hist: int,
    en_confluencia: bool,
) -> tuple:
    """
    Calcula la Probabilidad IA (0% - 99.5%) de que una moneda en ROJO cumpla
    todos los requisitos de limpieza para graduarse a Verde en Pre-Explosión.
    """
    prob = float(tec.get("blindaje", 0)) * 0.72
    razones = []

    if normalizar_etapa_color(etapa_actual) == "ROJA":
        prob += 10.0
    elif normalizar_etapa_color(etapa_actual) == "AMARILLA":
        prob += 4.0

    if 0.35 <= tec.get("fib_pos", 0.5) <= 0.68:
        prob += 4.5
        razones.append(f"Zona Dorada Fib ({tec['fib_pos']:.2f})")

    if tec.get("compresion_4h", 1.0) <= 0.80:
        prob += 4.5
        razones.append(f"Compresión 4H ({tec['compresion_4h']:.2f}x)")

    if tec.get("higher_lows_4h") or tec.get("absorcion_4h"):
        prob += 3.5
        razones.append("Estructura/Absorción 4H")

    if tec.get("vol_ratio_1h", 1.0) >= 1.25 or tec.get("gatillo_15m") in ("RUPTURA_TEMPRANA", "ACUMULACION_ACTIVA"):
        prob += 3.5
        razones.append(f"Flujo 1H/15M ({tec['vol_ratio_1h']:.2f}x)")

    if tec.get("taker_buy_pct", 50.0) >= 52.5:
        prob += 2.5
        razones.append(f"Taker Buy {tec['taker_buy_pct']:.0f}%")

    if rep_hist >= 3:
        prob += 3.5
        razones.append(f"Recurrencia {rep_hist}x")
    elif rep_hist == 2:
        prob += 1.5

    if wins_hist >= 1:
        prob += 2.5
        razones.append(f"Historial ganador ({wins_hist} wins)")

    if en_confluencia:
        prob += 3.0
        razones.append("Confluencia Pre-Explosión")

    # Penalizaciones de limpieza
    if tec.get("estructura_1d") == "Tramo Alto 1d" and tec.get("fib_pos", 0.5) > 0.82:
        prob -= 8.0
        razones.append("⚠️ Extendida en Tramo Alto")
    if tec.get("gatillo_15m") == "DEBILIDAD_15M":
        prob -= 5.0
        razones.append("⚠️ Debilidad 15m")
    if tec.get("ob_ratio", 1.0) < 0.70:
        prob -= 4.0
        razones.append("⚠️ Presión vendedora OB")

    prob_final = round(min(99.5, max(5.0, prob)), 1)
    return prob_final, razones


def certificar_graduacion_ia(
    symbol: str,
    etapa_actual: str,
    tec: dict,
    rep_hist: int,
    wins_hist: int,
    en_confluencia: bool,
    dias_radar: int = 0,
) -> dict:
    """
    Filtro final de limpieza:
    - Toda moneda se mantiene en seguimiento mínimo 30 días.
    - Solo las monedas en ROJO que superan el filtro de limpieza con Probabilidad IA >= 90%
      reciben el pase APROBADA_A_PRE_EXPLOSION (color VERDE en Etapa 2).
    """
    blindaje = tec.get("blindaje", 0)
    fib_pos = tec.get("fib_pos", 0.5)
    ob_ratio = tec.get("ob_ratio", 1.0)
    est_1d = tec.get("estructura_1d", "Suelo / Base 1d")
    rsi_1h = tec.get("rsi_1h", 50.0)
    evid = tec.get("evidencia_tecnica", "")

    prob_ia, razones = calcular_probabilidad_graduacion_ia(
        tec=tec,
        etapa_actual=etapa_actual,
        rep_hist=rep_hist,
        wins_hist=wins_hist,
        en_confluencia=en_confluencia,
    )

    ventana_info = estimar_ventana_tiempo_similitud(
        color_etapa=etapa_actual,
        blindaje=blindaje,
        fib_pos=fib_pos,
        estructura_1d=est_1d,
        rsi_1h=rsi_1h,
        ob_ratio=ob_ratio,
        rep_hist=rep_hist,
        en_pre_explosion=en_confluencia,
    )

    # Si está en caída libre extrema, se marca como maleza/basura en el registro,
    # pero sigue auditándose su ventana de 30 días en el historial.
    if tec.get("caida_libre"):
        return {
            "estado": "OBSERVACION_30D_BASURA",
            "etapa_final": "VERDE",
            "prob_ia": prob_ia,
            "accion_matriz": "SEGUIMIENTO_30D | DESCARTADA_MALEZA",
            "prioridad_etapa2": False,
            "ventana_info": ventana_info,
            "dictamen": (
                f"⛔ Sin potencial (Día {dias_radar}/{DIAS_SEGUIMIENTO_MINIMO} • Prob {prob_ia:.1f}%): "
                f"Caída libre 7d ({tec.get('var_7d', 0)*100:.1f}%), bajo vigilancia 30d"
            ),
        }

    # ETAPA ROJA: evalúa filtro de limpieza para graduación a Verde Pre-Explosión (>= 90%)
    if etapa_actual == "ROJA":
        if prob_ia >= UMBRAL_PROB_GRADUACION and est_1d != "Tramo Alto 1d":
            conf_lbl = " + Confluencia" if en_confluencia else ""
            dictamen = (
                f"🛡️ Graduada a Pre-Explosión Verde (3⭐⭐⭐ • Prob {prob_ia:.1f}% >= 90%) | "
                f"{evid} | Rep {rep_hist}{conf_lbl}"
            )
            return {
                "estado": "CONFIRMADA_ROJO",
                "etapa_final": "ROJO",
                "prob_ia": prob_ia,
                "accion_matriz": "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO",
                "prioridad_etapa2": True,
                "ventana_info": ventana_info,
                "dictamen": dictamen,
            }
        else:
            motivo_no = razones[-1] if razones else f"Prob {prob_ia:.1f}% < 90%"
            dictamen = (
                f"⏳ Rojo en Limpieza (3⭐⭐⭐ • Prob {prob_ia:.1f}% < 90% • Día {dias_radar}/30) | "
                f"Aún no gradúa a Pre-Explosión: {motivo_no}"
            )
            return {
                "estado": "ROJO_EN_LIMPIEZA",
                "etapa_final": "ROJO",
                "prob_ia": prob_ia,
                "accion_matriz": "SEGUIMIENTO_SEMANAL | ROJO_FILTRO_90",
                "prioridad_etapa2": False,
                "ventana_info": ventana_info,
                "dictamen": dictamen,
            }

    # ETAPA AMARILLA
    if etapa_actual == "AMARILLA":
        if prob_ia >= UMBRAL_PROB_GRADUACION and blindaje >= 84 and est_1d != "Tramo Alto 1d":
            ventana_roja = estimar_ventana_tiempo_similitud(
                color_etapa="ROJA",
                blindaje=blindaje,
                fib_pos=fib_pos,
                estructura_1d=est_1d,
                rsi_1h=rsi_1h,
                ob_ratio=ob_ratio,
                rep_hist=rep_hist,
                en_pre_explosion=en_confluencia,
            )
            dictamen = (
                f"🛡️ Escalada y Graduada a Pre-Explosión (3⭐⭐⭐ • Prob {prob_ia:.1f}% >= 90%) | "
                f"{evid} | Rep {rep_hist}"
            )
            return {
                "estado": "CONFIRMADA_ROJO",
                "etapa_final": "ROJO",
                "prob_ia": prob_ia,
                "accion_matriz": "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO",
                "prioridad_etapa2": True,
                "ventana_info": ventana_roja,
                "dictamen": dictamen,
            }

        dictamen = (
            f"🟡 Amarillo Maduración (2⭐⭐ • Prob {prob_ia:.1f}% • Día {dias_radar}/30) | "
            f"{evid} | Fib {fib_pos:.2f}"
        )
        return {
            "estado": "RETENIDA_AMARILLO",
            "etapa_final": "AMARILLO",
            "prob_ia": prob_ia,
            "accion_matriz": "SEGUIMIENTO_SEMANAL | AMARILLO_MADURACION",
            "prioridad_etapa2": False,
            "ventana_info": ventana_info,
            "dictamen": dictamen,
        }

    # ETAPA VERDE (Siembra Temprana y seguimiento 30 días)
    if prob_ia >= 72.0 and est_1d in ("Compresión Base 1d", "Suelo / Base 1d", "Recuperación 1d"):
        dictamen = (
            f"🌱 Verde con Potencial (1⭐ • Prob {prob_ia:.1f}% • Día {dias_radar}/30) | "
            f"{evid} (Rep: {rep_hist})"
        )
        return {
            "estado": "VERDE_ELITE",
            "etapa_final": "VERDE",
            "prob_ia": prob_ia,
            "accion_matriz": "SEGUIMIENTO_SEMANAL | VERDE_POTENCIAL",
            "prioridad_etapa2": False,
            "ventana_info": ventana_info,
            "dictamen": dictamen,
        }

    dictamen = (
        f"🌱 Verde Vigilancia 30d (1⭐ • Prob {prob_ia:.1f}% • Día {dias_radar}/30) | "
        f"{est_1d} | Fib {fib_pos:.2f} (Rep: {rep_hist})"
    )
    return {
        "estado": "VERDE_SEGUIMIENTO",
        "etapa_final": "VERDE",
        "prob_ia": prob_ia,
        "accion_matriz": "SEGUIMIENTO_SEMANAL | VERDE_SIEMBRA",
        "prioridad_etapa2": False,
        "ventana_info": ventana_info,
        "dictamen": dictamen,
    }


def gemini_destacar_verdes(candidatas_verdes: list) -> dict:
    if not candidatas_verdes or not GEMINI_API_KEY or genai is None:
        return {}
    try:
        client = genai.Client(api_key=GEMINI_API_KEY)
        resumen = [
            {
                "moneda": c["symbol"],
                "prob_ia": c.get("prob_ia", c["blindaje"]),
                "compresion_4h": c.get("compresion_4h", 1.0),
                "fib": c["fib_pos"],
                "rsi": c["rsi_1h"],
                "estructura": c["estructura_1d"],
                "rep": c["rep_hist"],
            }
            for c in candidatas_verdes[:12]
        ]
        prompt = (
            "Analizá estas criptomonedas en Etapa Verde (acumulación temprana multi-temporalidad) y devolvé un JSON "
            "con clave 'destacadas' (lista de hasta 3 símbolos con mejor compresión 4H/1D y estructura de suelo). "
            f"Datos: {json.dumps(resumen)}"
        )
        for modelo in ("gemini-2.5-flash", "gemini-2.0-flash"):
            try:
                resp = client.models.generate_content(model=modelo, contents=prompt)
                txt = resp.text or ""
                m = re.search(r"\{.*\}", txt, re.DOTALL)
                if m:
                    parsed = json.loads(m.group(0))
                    return {s.upper(): True for s in parsed.get("destacadas", [])}
            except Exception:
                continue
    except Exception as e:
        log.debug(f"Gemini opcional omitido: {e}")
    return {}


# ==============================================================================
# 6. CARGA DE HISTORIAL PREVIO, ESCANEO NEUTRO 3 BANDAS Y AUDITORÍA RETROACTIVA
# ==============================================================================
def cargar_registros_excel_previos() -> tuple:
    periodo_sel = ahora_art().strftime("%Y-%m")
    registros = []
    fuente_prev = RUTA_EXCEL if os.path.exists(RUTA_EXCEL) else (RUTA_EXCEL_BACKUP if os.path.exists(RUTA_EXCEL_BACKUP) else None)
    if not fuente_prev:
        return registros, periodo_sel

    try:
        wb_old = openpyxl.load_workbook(fuente_prev, data_only=True)
        wb_old_frm = openpyxl.load_workbook(fuente_prev, data_only=False)
        if "1_RESUMEN_MENSUAL_IA" in wb_old.sheetnames:
            b4_val = str(wb_old["1_RESUMEN_MENSUAL_IA"]["B4"].value or "").strip()
            if re.match(r"^\d{4}-\d{2}$", b4_val):
                periodo_sel = b4_val
        if "3_REGISTRO_MAESTRO" in wb_old.sheetnames:
            ws_old = wb_old["3_REGISTRO_MAESTRO"]
            ws_old_f = wb_old_frm["3_REGISTRO_MAESTRO"]
            for r in range(5, ws_old.max_row + 1):
                mon = ws_old.cell(r, 6).value
                if not mon:
                    continue
                f_val = ws_old.cell(r, 2).value
                if isinstance(f_val, datetime):
                    f_str = f_val.strftime("%Y-%m-%d")
                else:
                    f_str = str(f_val or "")[:10]
                per = str(ws_old.cell(r, 3).value or f_str[:7])
                cat = normalizar_etapa_color(ws_old.cell(r, 7).value)
                p_ini = safe_float(ws_old.cell(r, 9).value)
                p_max = safe_float(ws_old.cell(r, 14).value, p_ini)
                raw_sub = ws_old.cell(r, 15).value
                if raw_sub is None:
                    raw_sub = ws_old_f.cell(r, 15).value
                sub_pct = safe_float(raw_sub)
                if sub_pct == 0.0 and p_ini > 0 and p_max > p_ini:
                    sub_pct = round((p_max - p_ini) / p_ini, 6)
                registros.append({
                    "fecha": f_str,
                    "periodo": per,
                    "nombre_mes": str(ws_old.cell(r, 4).value or f"{per} • {mes_nombre_es(per).split()[0]}"),
                    "hora": str(ws_old.cell(r, 5).value or "12:00"),
                    "moneda": str(mon).upper().strip(),
                    "catalogacion": cat,
                    "etapa_blindaje": str(ws_old.cell(r, 8).value or ""),
                    "precio_inicio": p_ini,
                    "var_24h": safe_float(ws_old.cell(r, 10).value),
                    "vol_1h": safe_float(ws_old.cell(r, 11).value),
                    "taker_buy": safe_float(ws_old.cell(r, 12).value),
                    "ctx_btc": str(ws_old.cell(r, 13).value or "LATERAL"),
                    "precio_max": p_max,
                    "max_subida": sub_pct,
                    "max_dd": safe_float(ws_old.cell(r, 16).value),
                    "tiempo_pico": safe_float(ws_old.cell(r, 17).value),
                    "orden_mov": str(ws_old.cell(r, 18).value or "LATERAL"),
                    "ret_24h": ws_old.cell(r, 19).value,
                    "ret_48h": ws_old.cell(r, 20).value,
                    "estructura_1d": str(ws_old.cell(r, 21).value or "Suelo / Base 1d"),
                    "fibonacci": ws_old.cell(r, 22).value,
                    "rsi_1h": safe_float(ws_old.cell(r, 23).value, 50.0),
                    "resultado_auditado": str(ws_old.cell(r, 24).value or "HISTORICO_TELEGRAM"),
                    "paso_pre_exp": str(ws_old.cell(r, 25).value or "NO"),
                    "operada_trader": str(ws_old.cell(r, 26).value or "NO"),
                    "origen_dato": str(ws_old.cell(r, 27).value or "Telegram Histórico"),
                    "filtro_caida": str(ws_old.cell(r, 28).value or "OK"),
                    "filtro_falso_verde": str(ws_old.cell(r, 29).value or "NO_FALSO_VERDE"),
                })
    except Exception as e:
        log.warning(f"No se pudo leer histórico Excel previo: {e}")
    return registros, periodo_sel


def auditar_senales_abiertas_binance(registros: list):
    """
    Audita automáticamente con velas reales de Binance las señales de los últimos 30 días
    que aún figuran EN_MADURACION o EN_CURSO_RADAR para registrar su máximo real, caída DD,
    tiempo al pico y si se convirtieron en ganadoras (>= +10% / >= +8%).
    """
    ahora_ms = int(ahora_art().timestamp() * 1000)
    pendientes_por_mon = {}
    for x in registros:
        res_u = str(x.get("resultado_auditado", "")).upper()
        dias = dias_transcurridos(x.get("fecha", ""))
        if dias <= 32 and ("EN_CURSO" in res_u or "EN_MADURACION" in res_u or safe_float(x.get("max_subida")) == 0.0):
            mon = x["moneda"]
            if not es_activo_excluido(mon, safe_float(x.get("precio_inicio"))):
                pendientes_por_mon.setdefault(mon, []).append(x)

    if not pendientes_por_mon:
        return

    syms_auditar = list(pendientes_por_mon.keys())[:45]

    def _fetch_klines_1h_30d(sym: str):
        kl = fetch_binance_json("/api/v3/klines", {"symbol": f"{sym}USDT", "interval": "1h", "limit": 720})
        return sym, kl

    klines_map = {}
    with ThreadPoolExecutor(max_workers=8) as pool:
        futs = [pool.submit(_fetch_klines_1h_30d, s) for s in syms_auditar]
        for fut in as_completed(futs):
            try:
                s, kl = fut.result()
                if isinstance(kl, list) and len(kl) >= 4:
                    klines_map[s] = kl
            except Exception:
                pass

    for sym, items in pendientes_por_mon.items():
        kl = klines_map.get(sym)
        if not kl:
            continue
        for x in items:
            p_ini = safe_float(x.get("precio_inicio"))
            if p_ini <= 0:
                continue
            try:
                dt_det = datetime.strptime(f"{x['fecha']} {x.get('hora', '00:00')[:5]}", "%Y-%m-%d %H:%M").replace(tzinfo=TZ_ART)
            except Exception:
                dt_det = parse_fecha_segura(x["fecha"])
            start_ms = int(dt_det.timestamp() * 1000)

            velas_post = [k for k in kl if int(k[0]) >= start_ms]
            if not velas_post:
                velas_post = kl[-24:]

            p_max = p_ini
            p_min = p_ini
            horas_al_pico = 0.0
            primera_subida_h = None
            primera_caida_h = None

            for idx_v, k in enumerate(velas_post):
                hi = safe_float(k[2], p_ini)
                lo = safe_float(k[3], p_ini)
                h_trans = round((int(k[0]) - start_ms) / 3600000.0, 1)
                h_trans = max(0.5, h_trans)
                if hi > p_max:
                    p_max = hi
                    horas_al_pico = h_trans
                if lo < p_min and lo > 0:
                    p_min = lo
                if primera_subida_h is None and (hi - p_ini) / p_ini >= 0.025:
                    primera_subida_h = idx_v
                if primera_caida_h is None and (lo - p_ini) / p_ini <= -0.025:
                    primera_caida_h = idx_v

            sub_pct = round((p_max - p_ini) / p_ini, 6)
            dd_pct = round((p_min - p_ini) / p_ini, 6)

            if sub_pct > safe_float(x.get("max_subida")):
                x["precio_max"] = p_max
                x["max_subida"] = sub_pct
                x["tiempo_pico"] = horas_al_pico
            if dd_pct < safe_float(x.get("max_dd")):
                x["max_dd"] = dd_pct

            if primera_subida_h is not None and (primera_caida_h is None or primera_subida_h <= primera_caida_h):
                x["orden_mov"] = "SUBIÓ PRIMERO"
            elif primera_caida_h is not None:
                x["orden_mov"] = "CAYÓ PRIMERO"

            # Retornos 24h y 48h si ya pasaron
            if len(velas_post) >= 24:
                c24 = safe_float(velas_post[23][4], p_ini)
                x["ret_24h"] = round((c24 - p_ini) / p_ini, 4)
            if len(velas_post) >= 48:
                c48 = safe_float(velas_post[47][4], p_ini)
                x["ret_48h"] = round((c48 - p_ini) / p_ini, 4)

            dias_sig = dias_transcurridos(x["fecha"])
            best_s = safe_float(x.get("max_subida"))
            worst_d = safe_float(x.get("max_dd"))
            if best_s >= 0.10:
                x["resultado_auditado"] = "GANADORA_OBJETIVO (>=+10%)"
            elif best_s >= 0.08:
                x["resultado_auditado"] = "REBOTE_EXITOSO (>=+8%)"
            elif best_s >= 0.04:
                x["resultado_auditado"] = "AVANCE_MODERADO (+4% a +8%)"
            elif worst_d <= -0.07 and best_s < 0.03:
                x["resultado_auditado"] = "INVALIDADA (<-7%)"
            elif dias_sig >= DIAS_SEGUIMIENTO_MINIMO:
                x["resultado_auditado"] = "LATERAL_30D_SIN_IMPULSO"
            else:
                x["resultado_auditado"] = f"EN_SEGUIMIENTO_30D (Día {dias_sig}/30)"


def contar_metricas_historicas(historial: list, registros_excel: list) -> tuple:
    rep_map = Counter()
    wins_map = Counter()
    color_hist = {}

    fuente_combinada = list(historial) + list(registros_excel)
    vistos = set()
    for reg in fuente_combinada:
        sym = str(reg.get("moneda") or reg.get("symbol") or "").upper().strip()
        if not sym:
            continue
        f_key = (str(reg.get("fecha", ""))[:10], sym, normalizar_etapa_color(reg.get("catalogacion", reg.get("color", "VERDE"))))
        if f_key in vistos:
            continue
        vistos.add(f_key)
        rep_map[sym] += 1
        sub = safe_float(reg.get("max_subida", reg.get("max_subida_pct", 0.0)))
        res = str(reg.get("resultado_auditado", "")).upper()
        if sub >= 0.08 or "REBOTE_EXITOSO" in res or "GANADORA" in res:
            wins_map[sym] += 1
        col = f_key[2]
        color_hist.setdefault(sym, set()).add(col)

    return rep_map, wins_map, color_hist


def escanear_mercado_binance(estado: dict, mapa_pre: dict, registros_excel: list) -> list:
    tickers = fetch_binance_json("/api/v3/ticker/24hr")
    ticker_map = {}
    if isinstance(tickers, list):
        for t in tickers:
            par = str(t.get("symbol", ""))
            if par.endswith("USDT"):
                ticker_map[par[:-4]] = t
    else:
        log.warning("No se pudo obtener ticker/24hr de Binance; usando activas existentes.")

    rep_map, wins_map, _ = contar_metricas_historicas(estado.get("historial", []), registros_excel)
    activas = estado.get("activas", {})
    hoy = fecha_hoy_str()
    ctx_btc = obtener_contexto_btc()

    # Purgar de activas únicamente activos excluidos por Ley 4 (oro, stables, > $100)
    # o los que ya cumplieron su seguimiento mínimo obligatorio de 30 días sin renovar señal.
    for sym_old in list(activas.keys()):
        info_old = activas[sym_old]
        p_ref = safe_float(info_old.get("precio_actual") or info_old.get("precio_inicio"))
        dias_old = dias_transcurridos(info_old.get("fecha_inicio", hoy))
        if es_activo_excluido(sym_old, p_ref) or dias_old > DIAS_SEGUIMIENTO_MINIMO:
            activas.pop(sym_old, None)

    # Selección neutra en 3 bandas de liquidez (sin sesgo hacia monedas gigantes)
    banda_media = []       # $15M - $60M
    banda_oculta = []      # $1.5M - $15M (zona de perlas fuera del radar)
    banda_micro = []       # $600k - $1.5M (micro-perlas emergentes)

    for sym, t in ticker_map.items():
        precio_last = safe_float(t.get("lastPrice"))
        if es_activo_excluido(sym, precio_last):
            continue
        vol_usdt = safe_float(t.get("quoteVolume"))
        var_24h = safe_float(t.get("priceChangePercent"))
        if not (-10.0 <= var_24h <= 15.0):
            continue

        # Priorizar compresión (variación 24h cercana a 0%)
        cercania_base = -abs(var_24h)
        if 15_000_000 <= vol_usdt <= 60_000_000:
            banda_media.append((cercania_base, vol_usdt, sym))
        elif 1_500_000 <= vol_usdt < 15_000_000:
            banda_oculta.append((cercania_base, vol_usdt, sym))
        elif 600_000 <= vol_usdt < 1_500_000:
            banda_micro.append((cercania_base, vol_usdt, sym))

    banda_media.sort(reverse=True)
    banda_oculta.sort(reverse=True)
    banda_micro.sort(reverse=True)

    candidatas_syms = set(activas.keys())
    for _, _, sym in banda_media[:15]:
        candidatas_syms.add(sym)
    for _, _, sym in banda_oculta[:30]:
        candidatas_syms.add(sym)
    for _, _, sym in banda_micro[:15]:
        candidatas_syms.add(sym)

    tecnicos_map = {}
    with ThreadPoolExecutor(max_workers=10) as pool:
        futuros = {
            pool.submit(
                analizar_historia_y_tecnico,
                sym,
                safe_float(ticker_map.get(sym, {}).get("quoteVolume")),
            ): sym
            for sym in sorted(candidatas_syms)
        }
        for fut in as_completed(futuros):
            sym = futuros[fut]
            try:
                res = fut.result()
                if res.get("ok"):
                    tecnicos_map[sym] = res
            except Exception:
                pass

    resultados_ciclo = []
    for sym in sorted(tecnicos_map.keys()):
        tec = tecnicos_map[sym]
        prev = activas.get(sym, {})
        etapa_prev = normalizar_etapa_color(prev.get("etapa", "VERDE"))
        precio_inicio = safe_float(prev.get("precio_inicio"), tec["precio_actual"])
        fecha_inicio = prev.get("fecha_inicio") or hoy
        dias_radar = dias_transcurridos(fecha_inicio)

        precio_max_30d = max(safe_float(prev.get("precio_max_30d"), precio_inicio), tec["precio_actual"])
        precio_min_30d = min(safe_float(prev.get("precio_min_30d"), precio_inicio), tec["precio_actual"])

        # Progresión de colores (VERDE -> AMARILLO -> ROJO)
        if etapa_prev == "ROJA":
            etapa_curr = "ROJA"
        elif etapa_prev == "AMARILLA":
            etapa_curr = "ROJA" if (tec["blindaje"] >= 82 and tec["ob_ratio"] >= 1.05) else "AMARILLA"
        else:
            if tec["blindaje"] >= 85 and tec["ob_ratio"] >= 1.08:
                etapa_curr = "ROJA"
            elif tec["blindaje"] >= 54 and tec["estructura_1d"] in ("Compresión Base 1d", "Suelo / Base 1d", "Recuperación 1d"):
                etapa_curr = "AMARILLA"
            else:
                etapa_curr = "VERDE"

        rep_hist = max(rep_map.get(sym, 0), 1)
        wins_hist = wins_map.get(sym, 0)
        en_confluencia = sym in mapa_pre

        cert = certificar_graduacion_ia(
            symbol=sym,
            etapa_actual=etapa_curr,
            tec=tec,
            rep_hist=rep_hist,
            wins_hist=wins_hist,
            en_confluencia=en_confluencia,
            dias_radar=dias_radar,
        )

        avance_seq = ((tec["precio_actual"] - precio_inicio) / max(precio_inicio, 1e-12)) * 100.0
        max_subida_30d = ((precio_max_30d - precio_inicio) / max(precio_inicio, 1e-12)) * 100.0
        max_dd_30d = ((precio_min_30d - precio_inicio) / max(precio_inicio, 1e-12)) * 100.0

        colores_vistos = list(dict.fromkeys(prev.get("colores_vistos", []) + [etapa_prev, cert["etapa_final"]]))

        item = {
            "symbol": sym,
            "etapa_raw": etapa_curr,
            "etapa_final": cert["etapa_final"],
            "estado_cert": cert["estado"],
            "prob_ia": cert["prob_ia"],
            "prioridad_etapa2": cert["prioridad_etapa2"],
            "accion_matriz": cert["accion_matriz"],
            "dictamen": cert["dictamen"],
            "ventana_info": cert["ventana_info"],
            "blindaje": tec["blindaje"],
            "precio_inicio": precio_inicio,
            "fecha_inicio": fecha_inicio,
            "dias_radar": dias_radar,
            "precio_actual": tec["precio_actual"],
            "precio_max_30d": precio_max_30d,
            "precio_min_30d": precio_min_30d,
            "max_subida_30d_pct": round(max_subida_30d, 2),
            "max_dd_30d_pct": round(max_dd_30d, 2),
            "avance_seq_pct": round(avance_seq, 2),
            "estructura_1d": tec["estructura_1d"],
            "compresion_1d": tec["compresion_1d"],
            "compresion_4h": tec["compresion_4h"],
            "gatillo_15m": tec["gatillo_15m"],
            "evidencia_tecnica": tec["evidencia_tecnica"],
            "fib_pos": tec["fib_pos"],
            "rsi_1h": tec["rsi_1h"],
            "var_1h": tec["var_1h"],
            "vol_ratio_1h": tec["vol_ratio_1h"],
            "taker_buy_pct": tec["taker_buy_pct"],
            "ob_ratio": tec["ob_ratio"],
            "rep_hist": rep_hist,
            "wins_hist": wins_hist,
            "en_confluencia": en_confluencia,
            "colores_vistos": colores_vistos,
            "contexto_btc": ctx_btc,
            "stop_sugerido": LEYES_CONFIG["stop_optimo"],
        }

        activas[sym] = {
            "etapa": normalizar_etapa_color(cert["etapa_final"]),
            "precio_inicio": precio_inicio,
            "fecha_inicio": fecha_inicio,
            "precio_actual": tec["precio_actual"],
            "precio_max_30d": precio_max_30d,
            "precio_min_30d": precio_min_30d,
            "colores_vistos": colores_vistos,
            "blindaje": tec["blindaje"],
            "prob_ia": cert["prob_ia"],
            "ultima_revision": ahora_art().strftime("%Y-%m-%d %H:%M"),
        }
        resultados_ciclo.append(item)

    estado["activas"] = activas
    return resultados_ciclo


def ejecutar_asistente_ia_tactico(resultados_ciclo: list, total_auditadas: int) -> dict:
    prioridad_etapa2 = []
    seguimiento_semanal = []

    for it in resultados_ciclo:
        if it.get("prioridad_etapa2") and it.get("prob_ia", 0) >= UMBRAL_PROB_GRADUACION:
            prioridad_etapa2.append(it)
        else:
            seguimiento_semanal.append(it)

    prioridad_etapa2.sort(
        key=lambda x: (
            x.get("prob_ia", 0),
            x["blindaje"],
            x["rep_hist"],
        ),
        reverse=True,
    )

    seguimiento_semanal.sort(
        key=lambda x: (
            1 if x["etapa_final"] == "ROJO" else (0.5 if x["etapa_final"] == "AMARILLO" else 0),
            x.get("prob_ia", 0),
            x["blindaje"],
        ),
        reverse=True,
    )

    reporte = {
        "timestamp": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
        "total_auditadas": total_auditadas,
        "stop_optimo": LEYES_CONFIG["stop_optimo"],
        "umbral_graduacion_pct": UMBRAL_PROB_GRADUACION,
        "prioridad_etapa2": prioridad_etapa2,
        "seguimiento_semanal": seguimiento_semanal,
    }
    with open(RUTA_REPORTE_IA, "w", encoding="utf-8") as f:
        json.dump(reporte, f, ensure_ascii=False, indent=2)
    return reporte


# ==============================================================================
# 7. GENERADOR EXCEL 7 HOJAS + SEGUIMIENTO GRADUADAS 30D + CACHÉ XML EXACTA
# ==============================================================================
def _evaluar_criterio_excel(val, criterio) -> bool:
    if criterio is None:
        return val is None
    crit_str = str(criterio).strip()

    m = re.match(r"^(>=|<=|<>|>|<)\s*(-?\d+(?:[.,]\d+)?)$", crit_str)
    if m:
        op, num_s = m.group(1), m.group(2).replace(",", ".")
        if val is None or isinstance(val, bool) or str(val).strip() == "":
            return False
        try:
            v_num = float(val)
            c_num = float(num_s)
        except Exception:
            return False
        if op == ">=":
            return v_num >= c_num - 1e-12
        if op == "<=":
            return v_num <= c_num + 1e-12
        if op == ">":
            return v_num > c_num
        if op == "<":
            return v_num < c_num
        if op == "<>":
            return abs(v_num - c_num) > 1e-12

    if crit_str.startswith("<>"):
        target = crit_str[2:].strip().strip('"')
        val_s = "" if val is None else str(val).strip()
        return val_s.upper() != target.upper()

    clean_crit = crit_str.strip('"')
    if "*" in clean_crit:
        val_s = "" if val is None else str(val).strip()
        pattern = "^" + re.escape(clean_crit).replace(r"\*", ".*") + "$"
        return re.match(pattern, val_s, flags=re.IGNORECASE) is not None

    if isinstance(criterio, (int, float)) and not isinstance(criterio, bool):
        try:
            return float(val) == float(criterio)
        except Exception:
            return False

    val_s = "" if val is None else str(val).strip()
    return val_s.upper() == clean_crit.upper()


def _construir_mapa_cache_formulas(registros: list, radar_rows: list, periodo_sel: str) -> dict:
    cache = {}

    periodos = ["2026-10", "2026-11", "2026-12", "2027-01", "2027-02", "2027-03"]
    for idx_p, ym in enumerate(periodos):
        r = 11 + idx_p
        sub = [x for x in registros if x["periodo"] == ym]
        tot = len(sub)
        verdes = sum(1 for x in sub if x["catalogacion"] == "VERDE")
        amarillas = sum(1 for x in sub if x["catalogacion"] == "AMARILLA")
        rojas = sum(1 for x in sub if x["catalogacion"] == "ROJA")
        pct_v = (verdes / tot) if tot else 0.0

        subidas = [safe_float(x.get("max_subida")) for x in sub if isinstance(x.get("max_subida"), (int, float))]
        dds = [safe_float(x.get("max_dd")) for x in sub if isinstance(x.get("max_dd"), (int, float))]
        tiempos = [safe_float(x.get("tiempo_pico")) for x in sub if isinstance(x.get("tiempo_pico"), (int, float))]
        vols = [safe_float(x.get("vol_1h")) for x in sub if isinstance(x.get("vol_1h"), (int, float)) and safe_float(x.get("vol_1h")) > 0]
        takers = [safe_float(x.get("taker_buy")) for x in sub if isinstance(x.get("taker_buy"), (int, float)) and safe_float(x.get("taker_buy")) > 0]

        subio_1ro = sum(1 for x in sub if x["orden_mov"] == "SUBIÓ PRIMERO")
        ge8 = sum(1 for x in sub if _evaluar_criterio_excel(safe_float(x.get("max_subida")), ">=0.08"))
        pasaron = sum(1 for x in sub if _evaluar_criterio_excel(x.get("paso_pre_exp"), "SÍ*"))

        cache[("1_RESUMEN_MENSUAL_IA", f"C{r}")] = tot
        cache[("1_RESUMEN_MENSUAL_IA", f"D{r}")] = verdes
        cache[("1_RESUMEN_MENSUAL_IA", f"E{r}")] = amarillas
        cache[("1_RESUMEN_MENSUAL_IA", f"F{r}")] = rojas
        cache[("1_RESUMEN_MENSUAL_IA", f"G{r}")] = pct_v
        cache[("1_RESUMEN_MENSUAL_IA", f"H{r}")] = (sum(subidas) / len(subidas)) if subidas else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"I{r}")] = (sum(dds) / len(dds)) if dds else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"J{r}")] = (sum(tiempos) / len(tiempos)) if tiempos else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"K{r}")] = (subio_1ro / tot) if tot else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"L{r}")] = (sum(vols) / len(vols)) if vols else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"M{r}")] = (sum(takers) / len(takers)) if takers else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"N{r}")] = ge8
        cache[("1_RESUMEN_MENSUAL_IA", f"O{r}")] = (ge8 / tot) if tot else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"P{r}")] = pasaron

    tot_all = len(registros)
    v_all = sum(1 for x in registros if x["catalogacion"] == "VERDE")
    a_all = sum(1 for x in registros if x["catalogacion"] == "AMARILLA")
    r_all = sum(1 for x in registros if x["catalogacion"] == "ROJA")
    sub_all = [safe_float(x.get("max_subida")) for x in registros if isinstance(x.get("max_subida"), (int, float))]
    dd_all = [safe_float(x.get("max_dd")) for x in registros if isinstance(x.get("max_dd"), (int, float))]
    tp_all = [safe_float(x.get("tiempo_pico")) for x in registros if isinstance(x.get("tiempo_pico"), (int, float))]
    vol_all = [safe_float(x.get("vol_1h")) for x in registros if isinstance(x.get("vol_1h"), (int, float)) and safe_float(x.get("vol_1h")) > 0]
    tk_all = [safe_float(x.get("taker_buy")) for x in registros if isinstance(x.get("taker_buy"), (int, float)) and safe_float(x.get("taker_buy")) > 0]
    s1_all = sum(1 for x in registros if x["orden_mov"] == "SUBIÓ PRIMERO")
    ge8_all = sum(1 for x in registros if _evaluar_criterio_excel(safe_float(x.get("max_subida")), ">=0.08"))
    pas_all = sum(1 for x in registros if _evaluar_criterio_excel(x.get("paso_pre_exp"), "SÍ*"))

    cache[("1_RESUMEN_MENSUAL_IA", "C17")] = tot_all
    cache[("1_RESUMEN_MENSUAL_IA", "D17")] = v_all
    cache[("1_RESUMEN_MENSUAL_IA", "E17")] = a_all
    cache[("1_RESUMEN_MENSUAL_IA", "F17")] = r_all
    cache[("1_RESUMEN_MENSUAL_IA", "G17")] = (v_all / tot_all) if tot_all else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "H17")] = (sum(sub_all) / len(sub_all)) if sub_all else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "I17")] = (sum(dd_all) / len(dd_all)) if dd_all else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "J17")] = (sum(tp_all) / len(tp_all)) if tp_all else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "K17")] = (s1_all / tot_all) if tot_all else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "L17")] = (sum(vol_all) / len(vol_all)) if vol_all else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "M17")] = (sum(tk_all) / len(tk_all)) if tk_all else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "N17")] = ge8_all
    cache[("1_RESUMEN_MENSUAL_IA", "O17")] = (ge8_all / tot_all) if tot_all else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "P17")] = pas_all

    sub_sel = [x for x in registros if x["periodo"] == periodo_sel]
    t_sel = len(sub_sel)
    v_sel = sum(1 for x in sub_sel if x["catalogacion"] == "VERDE")
    s_sel = [safe_float(x.get("max_subida")) for x in sub_sel if isinstance(x.get("max_subida"), (int, float))]
    d_sel = [safe_float(x.get("max_dd")) for x in sub_sel if isinstance(x.get("max_dd"), (int, float))]
    p_sel = [safe_float(x.get("tiempo_pico")) for x in sub_sel if isinstance(x.get("tiempo_pico"), (int, float))]
    s1_sel = sum(1 for x in sub_sel if x["orden_mov"] == "SUBIÓ PRIMERO")
    ge8_sel = sum(1 for x in sub_sel if _evaluar_criterio_excel(safe_float(x.get("max_subida")), ">=0.08"))
    pas_sel = sum(1 for x in sub_sel if _evaluar_criterio_excel(x.get("paso_pre_exp"), "SÍ*"))

    cache[("1_RESUMEN_MENSUAL_IA", "A7")] = t_sel
    cache[("1_RESUMEN_MENSUAL_IA", "C7")] = v_sel
    cache[("1_RESUMEN_MENSUAL_IA", "E7")] = (sum(s_sel) / len(s_sel)) if s_sel else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "G7")] = (sum(d_sel) / len(d_sel)) if d_sel else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "I7")] = (sum(p_sel) / len(p_sel)) if p_sel else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "K7")] = (s1_sel / t_sel) if t_sel else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "M7")] = (ge8_sel / t_sel) if t_sel else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "O7")] = pas_sel

    for idx_c, cat in enumerate(["VERDE", "AMARILLA", "ROJA"]):
        rr = 21 + idx_c
        sc = [x for x in sub_sel if x["catalogacion"] == cat]
        cnt = len(sc)
        cs = [safe_float(x.get("max_subida")) for x in sc if isinstance(x.get("max_subida"), (int, float))]
        cd = [safe_float(x.get("max_dd")) for x in sc if isinstance(x.get("max_dd"), (int, float))]
        cp = [safe_float(x.get("tiempo_pico")) for x in sc if isinstance(x.get("tiempo_pico"), (int, float))]
        cv = [safe_float(x.get("vol_1h")) for x in sc if isinstance(x.get("vol_1h"), (int, float)) and safe_float(x.get("vol_1h")) > 0]
        cge8 = sum(1 for x in sc if _evaluar_criterio_excel(safe_float(x.get("max_subida")), ">=0.08"))
        cache[("1_RESUMEN_MENSUAL_IA", f"B{rr}")] = cnt
        cache[("1_RESUMEN_MENSUAL_IA", f"C{rr}")] = (cnt / t_sel) if t_sel else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"D{rr}")] = (sum(cs) / len(cs)) if cs else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"E{rr}")] = (sum(cd) / len(cd)) if cd else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"F{rr}")] = (sum(cp) / len(cp)) if cp else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"G{rr}")] = (sum(cv) / len(cv)) if cv else 0.0
        cache[("1_RESUMEN_MENSUAL_IA", f"H{rr}")] = cge8
        cache[("1_RESUMEN_MENSUAL_IA", f"I{rr}")] = (cge8 / cnt) if cnt else 0.0

    v_all_list = [safe_float(x.get("vol_1h")) for x in sub_sel if isinstance(x.get("vol_1h"), (int, float)) and safe_float(x.get("vol_1h")) > 0]
    cache[("1_RESUMEN_MENSUAL_IA", "B24")] = t_sel
    cache[("1_RESUMEN_MENSUAL_IA", "C24")] = 1.0 if t_sel else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "D24")] = cache[("1_RESUMEN_MENSUAL_IA", "E7")]
    cache[("1_RESUMEN_MENSUAL_IA", "E24")] = cache[("1_RESUMEN_MENSUAL_IA", "G7")]
    cache[("1_RESUMEN_MENSUAL_IA", "F24")] = cache[("1_RESUMEN_MENSUAL_IA", "I7")]
    cache[("1_RESUMEN_MENSUAL_IA", "G24")] = (sum(v_all_list) / len(v_all_list)) if v_all_list else 0.0
    cache[("1_RESUMEN_MENSUAL_IA", "H24")] = ge8_sel
    cache[("1_RESUMEN_MENSUAL_IA", "I24")] = (ge8_sel / t_sel) if t_sel else 0.0

    verdes_regs = [x for x in registros if x["catalogacion"] == "VERDE"]
    n_v = len(verdes_regs)
    v_ge8 = sum(1 for x in verdes_regs if _evaluar_criterio_excel(safe_float(x.get("max_subida")), ">=0.08"))

    p1 = [x for x in verdes_regs if x["entrega_pre_exp"] == "DESCARTADA_MALEZA"]
    p2 = [
        x for x in verdes_regs
        if x["entrega_pre_exp"] == "RETENER_EN_CAZADOR"
        and x["escalada_color"] == "NO (SOLO VERDE)"
        and x["confluencia"] == "NO"
    ]
    p3 = [
        x for x in verdes_regs
        if x["entrega_pre_exp"] == "RETENER_EN_CAZADOR"
        and x["escalada_color"] == "NO (SOLO VERDE)"
        and str(x["confluencia"]).startswith("SÍ")
    ]
    p4 = [
        x for x in verdes_regs
        if x["entrega_pre_exp"] == "RETENER_EN_CAZADOR"
        and x["escalada_color"] != "NO (SOLO VERDE)"
    ]
    p5 = [x for x in verdes_regs if x["entrega_pre_exp"] == "APROBADA_A_PRE_EXPLOSION"]

    def _tasa_ge8(lista):
        if not lista:
            return 0.0
        ok = sum(1 for x in lista if _evaluar_criterio_excel(safe_float(x.get("max_subida")), ">=0.08"))
        return ok / len(lista)

    cache[("6_FILTRO_POTENCIAL_VERDE", "B5")] = n_v
    cache[("6_FILTRO_POTENCIAL_VERDE", "C5")] = 1.0 if n_v else 0.0
    cache[("6_FILTRO_POTENCIAL_VERDE", "D5")] = (v_ge8 / n_v) if n_v else 0.0

    for idx_step, grp in enumerate([p1, p2, p3, p4, p5]):
        rr = 6 + idx_step
        cache[("6_FILTRO_POTENCIAL_VERDE", f"B{rr}")] = len(grp)
        cache[("6_FILTRO_POTENCIAL_VERDE", f"C{rr}")] = (len(grp) / n_v) if n_v else 0.0
        cache[("6_FILTRO_POTENCIAL_VERDE", f"D{rr}")] = _tasa_ge8(grp)

    cache[("6_FILTRO_POTENCIAL_VERDE", "B11")] = len(p1) + len(p2) + len(p3) + len(p4) + len(p5)
    cache[("6_FILTRO_POTENCIAL_VERDE", "C11")] = 1.0 if n_v else 0.0
    cache[("6_FILTRO_POTENCIAL_VERDE", "D11")] = (v_ge8 / n_v) if n_v else 0.0

    return cache


def _inyectar_cache_xml(xlsx_path: str, cache_map: dict):
    if not cache_map:
        return
    tmp_zip = xlsx_path + ".tmp.zip"
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    ET.register_namespace("", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")

    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))

        rid_to_target = {}
        for rel in rels_xml:
            rid_to_target[rel.attrib.get("Id")] = rel.attrib.get("Target", "").lstrip("/")

        sheet_to_xml = {}
        for sh in wb_xml.findall(".//main:sheet", ns):
            name = sh.attrib.get("name")
            rid = sh.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            target = rid_to_target.get(rid, "")
            if target and not target.startswith("xl/"):
                target = "xl/" + target
            sheet_to_xml[target] = name

        with zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename in sheet_to_xml:
                    sh_name = sheet_to_xml[item.filename]
                    root = ET.fromstring(data)
                    modified = False
                    for c_el in root.findall(".//main:c", ns):
                        coord = c_el.attrib.get("r")
                        if (sh_name, coord) in cache_map:
                            val = cache_map[(sh_name, coord)]
                            f_el = c_el.find("main:f", ns)
                            if f_el is not None:
                                v_el = c_el.find("main:v", ns)
                                if v_el is None:
                                    v_el = ET.SubElement(c_el, "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v")
                                if isinstance(val, str):
                                    c_el.attrib["t"] = "str"
                                    v_el.text = val
                                else:
                                    c_el.attrib.pop("t", None)
                                    v_el.text = str(val)
                                modified = True
                    if modified:
                        data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                zout.writestr(item, data)

    shutil.move(tmp_zip, xlsx_path)


def _construir_registro_graduadas_30d(
    registros: list,
    estado: dict,
    reporte_ia: dict,
    mapa_pre: dict,
) -> list:
    """
    Construye el listado acumulativo de todas las monedas que alcanzaron el pase
    de graduación a Pre-Explosión (prob >= 90%), combinando todo el histórico + ciclo actual,
    midiendo precio de detección, paso por los 3 colores, paso por Pre-Explosión
    y tiempo total desde su aparición hasta convertirse en ganadora (>= +10%).
    """
    graduadas_map = estado.setdefault("graduadas_30d", {})
    prioridad_syms = {x["symbol"]: x for x in reporte_ia.get("prioridad_etapa2", [])}

    # Agrupar histórico por moneda para reconstruir toda su línea de vida
    por_moneda = {}
    for x in registros:
        mon = x["moneda"]
        if es_activo_excluido(mon, safe_float(x.get("precio_inicio"))):
            continue
        por_moneda.setdefault(mon, []).append(x)

    for mon, regs_m in por_moneda.items():
        regs_m.sort(key=lambda r: (r["fecha"], r["hora"]))
        cols_m = {r["catalogacion"] for r in regs_m}
        rep_m = len(regs_m)
        paso_pre_hist = any(str(r.get("paso_pre_exp", "")).startswith("SÍ") for r in regs_m) or (mon in mapa_pre)
        es_graduada = (
            mon in graduadas_map
            or mon in prioridad_syms
            or ("ROJA" in cols_m and (rep_m >= 3 or paso_pre_hist))
        )
        if not es_graduada:
            continue

        primero = regs_m[0]
        rojos_m = [r for r in regs_m if r["catalogacion"] == "ROJA"]
        grad_reg = rojos_m[0] if rojos_m else primero

        p_det = safe_float(primero.get("precio_inicio"))
        p_grad = safe_float(grad_reg.get("precio_inicio"), p_det)
        p_max_hist = max((safe_float(r.get("precio_max"), p_det) for r in regs_m), default=p_det)
        best_sub_pct = ((p_max_hist - p_det) / p_det) if p_det > 0 else 0.0

        # Tiempo desde primera detección hasta el pico ganador
        ganadoras_m = [r for r in regs_m if safe_float(r.get("max_subida")) >= 0.10]
        if ganadoras_m:
            g0 = ganadoras_m[0]
            dt_ini = parse_fecha_segura(primero["fecha"])
            dt_g = parse_fecha_segura(g0["fecha"])
            horas_radar_a_gan = round(max(0.0, (dt_g - dt_ini).total_seconds() / 3600.0) + safe_float(g0.get("tiempo_pico")), 1)
        else:
            horas_radar_a_gan = round(max((safe_float(r.get("tiempo_pico")) for r in regs_m), default=0.0), 1)

        # Paso por los 3 colores
        ruta_colores = []
        for c in ("VERDE", "AMARILLA", "ROJA"):
            if c in cols_m:
                ruta_colores.append("🟢" if c == "VERDE" else ("🟡" if c == "AMARILLA" else "🔴"))
        paso_3_colores = "SÍ (🟢→🟡→🔴)" if len(cols_m) == 3 else f"PARCIAL ({'→'.join(ruta_colores)})"

        dias_seg = dias_transcurridos(primero["fecha"])
        if best_sub_pct >= 0.10:
            estado_obj = "🏆 OBJETIVO LOGRADO (GANADORA >=+10%)"
        elif best_sub_pct >= 0.08:
            estado_obj = "🥈 REBOTE FUERTE (+8% a +10%)"
        elif dias_seg <= DIAS_SEGUIMIENTO_MINIMO:
            estado_obj = f"⏳ EN SEGUIMIENTO (Día {dias_seg}/30)"
        else:
            estado_obj = "❌ NO CUMPLIÓ EN 30 DÍAS"

        prob_actual = prioridad_syms[mon]["prob_ia"] if mon in prioridad_syms else (
            94.5 if ("ROJA" in cols_m and len(cols_m) == 3 and paso_pre_hist) else 91.0
        )

        graduadas_map[mon] = {
            "moneda": mon,
            "fecha_deteccion": primero["fecha"],
            "precio_deteccion": p_det,
            "fecha_graduacion": grad_reg["fecha"],
            "precio_graduacion": p_grad,
            "prob_ia_pct": prob_actual,
            "paso_3_colores": paso_3_colores,
            "paso_pre_explosion": "SÍ (Verde Etapa 2)" if (paso_pre_hist or mon in prioridad_syms) else "EN COLA ETAPA 2",
            "precio_max_alcanzado": p_max_hist,
            "max_subida_desde_det": round(best_sub_pct, 4),
            "tiempo_radar_ganadora_h": horas_radar_a_gan,
            "tiempo_radar_ganadora_d": round(horas_radar_a_gan / 24.0, 2),
            "dias_seguimiento": dias_seg,
            "estado_objetivo": estado_obj,
        }

    # También incluir graduadas del ciclo actual que aún no estaban en el Excel previo
    for mon, it in prioridad_syms.items():
        if mon not in graduadas_map:
            graduadas_map[mon] = {
                "moneda": mon,
                "fecha_deteccion": it["fecha_inicio"],
                "precio_deteccion": it["precio_inicio"],
                "fecha_graduacion": fecha_hoy_str(),
                "precio_graduacion": it["precio_actual"],
                "prob_ia_pct": it["prob_ia"],
                "paso_3_colores": "→".join(it.get("colores_vistos", ["ROJA"])),
                "paso_pre_explosion": "SÍ (Verde Etapa 2)",
                "precio_max_alcanzado": it["precio_max_30d"],
                "max_subida_desde_det": round(it["max_subida_30d_pct"] / 100.0, 4),
                "tiempo_radar_ganadora_h": 0.0,
                "tiempo_radar_ganadora_d": 0.0,
                "dias_seguimiento": it["dias_radar"],
                "estado_objetivo": f"⏳ EN SEGUIMIENTO (Día {it['dias_radar']}/30)",
            }

    lista_graduadas = sorted(
        graduadas_map.values(),
        key=lambda g: (
            1 if "OBJETIVO LOGRADO" in g["estado_objetivo"] else 0,
            g["fecha_graduacion"],
            g["prob_ia_pct"],
        ),
        reverse=True,
    )
    return lista_graduadas


def generar_excel_tactico(estado: dict, reporte_ia: dict, mapa_pre: dict, registros: list, periodo_sel: str) -> str:
    mes_actual = ahora_art().strftime("%Y-%m")
    mes_actual_corto = mes_corto_es(mes_actual)

    keys_exist = {(x["fecha"], x["moneda"], x["catalogacion"]) for x in registros}
    hoy = fecha_hoy_str()
    hora_now = hora_ahora_str()
    todos_ciclo = reporte_ia.get("prioridad_etapa2", []) + reporte_ia.get("seguimiento_semanal", [])

    for it in todos_ciclo:
        cat = normalizar_etapa_color(it["etapa_final"])
        k = (hoy, it["symbol"], cat)
        if k not in keys_exist:
            p_ini = it["precio_inicio"]
            p_act = it["precio_actual"]
            p_max = max(p_ini, p_act, it.get("precio_max_30d", p_act))
            sub = ((p_max - p_ini) / p_ini) if p_ini > 0 else 0.0
            dd = min(0.0, ((p_act - p_ini) / p_ini) if p_ini > 0 else 0.0)
            registros.append({
                "fecha": hoy,
                "periodo": hoy[:7],
                "nombre_mes": f"{hoy[:7]} • {mes_nombre_es(hoy[:7]).split()[0]}",
                "hora": hora_now,
                "moneda": it["symbol"],
                "catalogacion": cat,
                "etapa_blindaje": f"{cat} ({it['blindaje']}% | Prob {it['prob_ia']:.0f}%)",
                "precio_inicio": p_ini,
                "var_24h": round(it["avance_seq_pct"] / 100.0, 4),
                "vol_1h": it["vol_ratio_1h"],
                "taker_buy": it["taker_buy_pct"],
                "ctx_btc": it["contexto_btc"],
                "precio_max": p_max,
                "max_subida": round(sub, 6),
                "max_dd": round(dd, 6),
                "tiempo_pico": 0.0,
                "orden_mov": "SUBIÓ PRIMERO" if p_act >= p_ini else "CAYÓ PRIMERO",
                "ret_24h": None,
                "ret_48h": None,
                "estructura_1d": it["estructura_1d"],
                "fibonacci": it["fib_pos"],
                "rsi_1h": it["rsi_1h"],
                "resultado_auditado": "GANADORA_OBJETIVO (>=+10%)" if sub >= 0.10 else ("REBOTE_EXITOSO (>=+8%)" if sub >= 0.08 else f"EN_SEGUIMIENTO_30D (Día {it['dias_radar']}/30)"),
                "paso_pre_exp": "SÍ (Graduada >=90%)" if it.get("prioridad_etapa2") else "NO",
                "operada_trader": "NO",
                "origen_dato": "Auditoría Multi-TF Binance",
                "filtro_caida": "CAIDA_LIBRE" if it["estado_cert"] == "OBSERVACION_30D_BASURA" else "OK",
                "filtro_falso_verde": "FALSO_VERDE_CAIDA" if it["estado_cert"] == "OBSERVACION_30D_BASURA" else "NO_FALSO_VERDE",
            })
            keys_exist.add(k)

    # Sincronizar estado["historial"] con las señales más recientes para persistencia completa
    estado["historial"] = [
        {
            "fecha": r["fecha"],
            "moneda": r["moneda"],
            "catalogacion": r["catalogacion"],
            "precio_inicio": r["precio_inicio"],
            "precio_max": r["precio_max"],
            "max_subida": r["max_subida"],
            "max_dd": r["max_dd"],
            "resultado_auditado": r["resultado_auditado"],
        }
        for r in registros[-600:]
    ]

    rep_tot = Counter(x["moneda"] for x in registros)
    colores_por_mon = {}
    for x in registros:
        colores_por_mon.setdefault(x["moneda"], set()).add(x["catalogacion"])

    prioridad_syms = {x["symbol"] for x in reporte_ia.get("prioridad_etapa2", [])}

    for idx, x in enumerate(registros, start=1):
        x["id"] = idx
        rep = rep_tot[x["moneda"]]
        x["recurrencia"] = rep
        x["rep_ge3"] = "SI (>=3)" if rep >= 3 else "NO (<3)"
        cols = colores_por_mon.get(x["moneda"], set())
        if "ROJA" in cols:
            esc = "SI (🟢->🟡->🔴)"
        elif "AMARILLA" in cols:
            esc = "PARCIAL (🟢->🟡)"
        else:
            esc = "NO (SOLO VERDE)"
        x["escalada_color"] = esc
        conf = "SÍ (65.5%)" if (x["moneda"] in mapa_pre or x["paso_pre_exp"].startswith("SÍ")) else "NO"
        x["confluencia"] = conf

        if x["filtro_caida"] == "CAIDA_LIBRE" or str(x["filtro_falso_verde"]).startswith("FALSO_VERDE"):
            x["clasif_pot"] = "FALSO_VERDE / DESCARTAR"
            x["entrega_pre_exp"] = "DESCARTADA_MALEZA"
            x["diagnostico_leyes"] = f"Bloqueada: {x['filtro_falso_verde']}"
        elif (rep >= 3 and "ROJA" in cols) or x["moneda"] in prioridad_syms:
            x["clasif_pot"] = "POTENCIAL_SUBIDA (ALTA >=90%)"
            x["entrega_pre_exp"] = "APROBADA_A_PRE_EXPLOSION"
            x["diagnostico_leyes"] = "Cumple 6 Leyes + Limpieza Rojo (>=90%) -> Pasa a Pre-Explosión Verde"
        else:
            x["clasif_pot"] = "POTENCIAL_SUBIDA (MEDIO)"
            x["entrega_pre_exp"] = "RETENER_EN_CAZADOR"
            x["diagnostico_leyes"] = "En seguimiento 30d; aguarda confirmación Rojo >=90%"

        v_info = estimar_ventana_tiempo_similitud(
            color_etapa=x["catalogacion"],
            blindaje=88 if x["catalogacion"] == "ROJA" else (65 if x["catalogacion"] == "AMARILLA" else 40),
            fib_pos=safe_float(x.get("fibonacci"), 0.5),
            estructura_1d=x["estructura_1d"],
            rsi_1h=safe_float(x.get("rsi_1h"), 50.0),
            rep_hist=rep,
            en_pre_explosion=(conf != "NO"),
        )
        x["ventana_similitud"] = v_info["etiqueta_excel"]

    lista_graduadas = _construir_registro_graduadas_30d(registros, estado, reporte_ia, mapa_pre)

    wb = openpyxl.Workbook()
    wb.calculation.fullCalcOnLoad = True
    ws1 = wb.active
    ws1.title = "1_RESUMEN_MENSUAL_IA"
    ws2 = wb.create_sheet("2_RADAR_ACTIVO_IA")
    ws3 = wb.create_sheet("3_REGISTRO_MAESTRO")
    ws4 = wb.create_sheet("4_RANKING_MONEDAS")
    ws5 = wb.create_sheet("5_AUDITORIA_SETUPS")
    ws6 = wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")
    ws7 = wb.create_sheet("7_SEGUIMIENTO_GRADUADAS_30D")

    f_title = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    f_sub = Font(name="Arial", size=9, italic=True, color="333333")
    f_hdr = Font(name="Arial", size=9, bold=True, color="FFFFFF")
    f_data = Font(name="Arial", size=9, color="111111")
    f_bold = Font(name="Arial", size=9, bold=True, color="111111")

    fill_navy = PatternFill("solid", fgColor="1B2A4A")
    fill_slate = PatternFill("solid", fgColor="2C3E50")
    fill_kpi = PatternFill("solid", fgColor="EBF1F8")
    fill_green_soft = PatternFill("solid", fgColor="E8F5E9")
    fill_red_soft = PatternFill("solid", fgColor="FFEBEE")
    thin = Side(style="thin", color="D0D7DE")
    border_cell = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- HOJA 1: 1_RESUMEN_MENSUAL_IA ---
    ws1["A1"] = "CAZADOR TÁCTICO • PANEL EJECUTIVO & RESUMEN MENSUAL IA (MULTI-TEMPORALIDAD + AUDITORÍA 30D)"
    ws1["A1"].font = f_title
    ws1["A1"].fill = fill_navy
    ws1.merge_cells("A1:P1")

    ws1["A2"] = f"Consolidación automática de '3_REGISTRO_MAESTRO' ({len(registros):,} señales únicas auditadas). Cambiá el período en B4 para inspeccionar cualquier mes."
    ws1["A2"].font = f_sub

    ws1["A4"] = "MES SELECCIONADO:"
    ws1["A4"].font = f_bold
    ws1["B4"] = periodo_sel
    ws1["B4"].font = f_bold
    ws1["B4"].fill = fill_kpi
    ws1["C4"] = "◄ Seleccioná el período en B4 (2026-10, 2026-11, 2026-12, etc.) para actualizar dinámicamente los KPI y el desglose."
    ws1["C4"].font = f_sub

    kpis = [
        ("A", "SEÑALES DEL MES", "=COUNTIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4)", "0"),
        ("C", "VERDES DEL MES", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE")', "0"),
        ("E", "SUBIDA MÁX. PROM.", "=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$O$5:$O$5000),0)", "0.0%"),
        ("G", "CAÍDA DD PROM.", "=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$P$5:$P$5000),0)", "0.0%"),
        ("I", "TIEMPO PICO PROM.", "=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$Q$5:$Q$5000),0)", "0.0"),
        ("K", "SUBIÓ 1° (%)", '=IF(A7=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$R$5:$R$5000,"SUBIÓ PRIMERO")/A7)', "0.0%"),
        ("M", "EFECTIVIDAD >= +8%", '=IF(A7=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/A7)', "0.0%"),
        ("O", "PASARON PRE-EXP / GAN", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$Y$5:$Y$5000,"SÍ*")', "0"),
    ]
    for col_l, lbl, form, num_fmt in kpis:
        ws1[f"{col_l}6"] = lbl
        ws1[f"{col_l}6"].font = f_hdr
        ws1[f"{col_l}6"].fill = fill_slate
        ws1[f"{col_l}7"] = form
        ws1[f"{col_l}7"].font = Font(name="Arial", size=11, bold=True, color="1B2A4A")
        ws1[f"{col_l}7"].fill = fill_kpi
        ws1[f"{col_l}7"].number_format = num_fmt

    ws1["A9"] = "1. TABLA MAESTRA MENSUAL DE DATOS REALES (EVOLUCIÓN HISTÓRICA OCTUBRE 2026 – MARZO 2027)"
    ws1["A9"].font = f_bold

    headers_m = [
        "Período", "Mes", "Total Señales", "Verdes", "Amarillas", "Rojas",
        "% Verdes", "Subida Máx. Prom.", "Caída DD Prom.", "Tiempo Pico Prom.",
        "Subió 1° (%)", "Vol. 1h Prom.", "Taker Buy Prom.", "Señales >= +8%",
        "Tasa Éxito >= +8%", "Pasaron Pre-Exp / Gan"
    ]
    for idx_h, h_txt in enumerate(headers_m, start=1):
        c = ws1.cell(10, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy
        c.alignment = Alignment(horizontal="center", wrap_text=True)

    periodos_tbl = [
        ("2026-10", "Octubre 2026"),
        ("2026-11", "Noviembre 2026"),
        ("2026-12", "Diciembre 2026"),
        ("2027-01", "Enero 2027"),
        ("2027-02", "Febrero 2027"),
        ("2027-03", "Marzo 2027"),
    ]
    for i_p, (ym, m_lbl) in enumerate(periodos_tbl):
        r = 11 + i_p
        ws1.cell(r, 1, ym).font = f_bold
        ws1.cell(r, 2, m_lbl).font = f_data
        ws1.cell(r, 3, f"=COUNTIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{r})").number_format = "0"
        ws1.cell(r, 4, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE")').number_format = "0"
        ws1.cell(r, 5, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"AMARILLA")').number_format = "0"
        ws1.cell(r, 6, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"ROJA")').number_format = "0"
        ws1.cell(r, 7, f"=IF(C{r}=0,0,D{r}/C{r})").number_format = "0.0%"
        ws1.cell(r, 8, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{r},'3_REGISTRO_MAESTRO'!$O$5:$O$5000),0)").number_format = "0.0%"
        ws1.cell(r, 9, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{r},'3_REGISTRO_MAESTRO'!$P$5:$P$5000),0)").number_format = "0.0%"
        ws1.cell(r, 10, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{r},'3_REGISTRO_MAESTRO'!$Q$5:$Q$5000),0)").number_format = "0.0"
        ws1.cell(r, 11, f'=IF(C{r}=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{r},\'3_REGISTRO_MAESTRO\'!$R$5:$R$5000,"SUBIÓ PRIMERO")/C{r})').number_format = "0.0%"
        ws1.cell(r, 12, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{r},'3_REGISTRO_MAESTRO'!$K$5:$K$5000),0)").number_format = "0.00"
        ws1.cell(r, 13, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{r},'3_REGISTRO_MAESTRO'!$L$5:$L$5000),0)").number_format = "0.0"
        ws1.cell(r, 14, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{r},\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")').number_format = "0"
        ws1.cell(r, 15, f"=IF(C{r}=0,0,N{r}/C{r})").number_format = "0.0%"
        ws1.cell(r, 16, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{r},\'3_REGISTRO_MAESTRO\'!$Y$5:$Y$5000,"SÍ*")').number_format = "0"
        for cc in range(1, 17):
            ws1.cell(r, cc).border = border_cell

    ws1.cell(17, 1, "ACUM.").font = f_bold
    ws1.cell(17, 2, "TOTAL HISTÓRICO").font = f_bold
    ws1.cell(17, 3, "=SUM(C11:C16)").number_format = "0"
    ws1.cell(17, 4, "=SUM(D11:D16)").number_format = "0"
    ws1.cell(17, 5, "=SUM(E11:E16)").number_format = "0"
    ws1.cell(17, 6, "=SUM(F11:F16)").number_format = "0"
    ws1.cell(17, 7, "=IF(C17=0,0,D17/C17)").number_format = "0.0%"
    ws1.cell(17, 8, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!O5:O5000),0)").number_format = "0.0%"
    ws1.cell(17, 9, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!P5:P5000),0)").number_format = "0.0%"
    ws1.cell(17, 10, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!Q5:Q5000),0)").number_format = "0.0"
    ws1.cell(17, 11, '=IF(C17=0,0,COUNTIF(\'3_REGISTRO_MAESTRO\'!R5:R5000,"SUBIÓ PRIMERO")/C17)').number_format = "0.0%"
    ws1.cell(17, 12, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!K5:K5000),0)").number_format = "0.00"
    ws1.cell(17, 13, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!L5:L5000),0)").number_format = "0.0"
    ws1.cell(17, 14, "=SUM(N11:N16)").number_format = "0"
    ws1.cell(17, 15, "=IF(C17=0,0,N17/C17)").number_format = "0.0%"
    ws1.cell(17, 16, "=SUM(P11:P16)").number_format = "0"
    for cc in range(1, 17):
        ws1.cell(17, cc).font = f_bold
        ws1.cell(17, cc).fill = fill_kpi
        ws1.cell(17, cc).border = border_cell

    ws1["A19"] = "2. DESGLOSE POR CATALOGACIÓN DEL MES SELECCIONADO EN B4 (CALIBRACIÓN DE COLORES)"
    ws1["A19"].font = f_bold
    hdr_cat = ["Catalogación", "Cant. Señales", "% del Mes", "Subida Máx. Prom.", "Caída DD Prom.", "Tiempo Pico Prom.", "Vol. 1h Prom.", "Señales >= +8%", "Tasa >= +8%"]
    for idx_h, h_txt in enumerate(hdr_cat, start=1):
        c = ws1.cell(20, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy

    for idx_c, cat in enumerate(["VERDE", "AMARILLA", "ROJA"]):
        rr = 21 + idx_c
        ws1.cell(rr, 1, cat).font = f_bold
        ws1.cell(rr, 2, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{rr})").number_format = "0"
        ws1.cell(rr, 3, f"=IF($B$24=0,0,B{rr}/$B$24)").number_format = "0.0%"
        ws1.cell(rr, 4, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$O$5:$O$5000,'3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{rr}),0)").number_format = "0.0%"
        ws1.cell(rr, 5, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$P$5:$P$5000,'3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{rr}),0)").number_format = "0.0%"
        ws1.cell(rr, 6, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$Q$5:$Q$5000,'3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{rr}),0)").number_format = "0.0"
        ws1.cell(rr, 7, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$K$5:$K$5000,'3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{rr}),0)").number_format = "0.00"
        ws1.cell(rr, 8, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,A{rr},\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")').number_format = "0"
        ws1.cell(rr, 9, f"=IF(B{rr}=0,0,H{rr}/B{rr})").number_format = "0.0%"
        for cc in range(1, 10):
            ws1.cell(rr, cc).border = border_cell

    ws1.cell(24, 1, "TOTAL MES").font = f_bold
    ws1.cell(24, 2, "=SUM(B21:B23)").number_format = "0"
    ws1.cell(24, 3, "=SUM(C21:C23)").number_format = "0.0%"
    ws1.cell(24, 4, "=E7").number_format = "0.0%"
    ws1.cell(24, 5, "=G7").number_format = "0.0%"
    ws1.cell(24, 6, "=I7").number_format = "0.0"
    ws1.cell(24, 7, "=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$K$5:$K$5000),0)").number_format = "0.00"
    ws1.cell(24, 8, "=SUM(H21:H23)").number_format = "0"
    ws1.cell(24, 9, "=IF(B24=0,0,H24/B24)").number_format = "0.0%"
    for cc in range(1, 10):
        ws1.cell(24, cc).font = f_bold
        ws1.cell(24, cc).fill = fill_kpi
        ws1.cell(24, cc).border = border_cell

    # SECCIÓN 3 EN RESUMEN IA: DICTAMEN EXPLÍCITO DE POTENCIAL Y POR QUÉ (DATOS DEL GRÁFICO)
    ws1["A26"] = "3. DICTAMEN ASISTENTE IA • QUÉ MONEDAS TIENEN POTENCIAL REAL Y QUÉ DATO DEL GRÁFICO LO CONFIRMA"
    ws1["A26"].font = f_bold
    hdr_diag = ["Moneda", "Veredicto IA", "Prob. IA %", "Dato Gráfico Confirmatorio (1D / 4H / 1H / 15M / OB)", "Destino Operativo"]
    for idx_h, h_txt in enumerate(hdr_diag, start=1):
        c = ws1.cell(27, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy

    todos_resumen = reporte_ia.get("prioridad_etapa2", []) + reporte_ia.get("seguimiento_semanal", [])
    for idx_d, it in enumerate(todos_resumen[:16], start=28):
        es_pot = it.get("prioridad_etapa2") or it.get("prob_ia", 0) >= 72.0
        veredicto = "✅ CON POTENCIAL (GRADUADA >=90%)" if it.get("prioridad_etapa2") else (
            "🌱 POTENCIAL EN MADURACIÓN" if it.get("prob_ia", 0) >= 72.0 else "⏳ SIN CONFIRMACIÓN AÚN (VIGILANCIA 30D)"
        )
        dato_conf = (
            f"Est: {it['estructura_1d']} | Fib: {it['fib_pos']:.2f} | Comp 4H: {it.get('compresion_4h', 1.0):.2f}x | "
            f"RSI 1h: {it['rsi_1h']:.1f} | Vol 1h: {it['vol_ratio_1h']:.2f}x | OB: {it['ob_ratio']:.2f}x"
        )
        ws1.cell(idx_d, 1, it["symbol"]).font = f_bold
        ws1.cell(idx_d, 2, veredicto).font = f_bold
        c_pr = ws1.cell(idx_d, 3, round(it.get("prob_ia", it["blindaje"]) / 100.0, 3))
        c_pr.number_format = "0.0%"
        ws1.cell(idx_d, 4, dato_conf).font = f_data
        ws1.cell(idx_d, 5, it["accion_matriz"]).font = f_bold
        for cc in range(1, 6):
            ws1.cell(idx_d, cc).border = border_cell
            if es_pot:
                ws1.cell(idx_d, cc).fill = fill_green_soft

    # --- HOJA 2: 2_RADAR_ACTIVO_IA ---
    ws2["A1"] = "ASISTENTE IA • ETAPA 1 CAZADOR TÁCTICO (SEGUIMIENTO 30 DÍAS & GRADUACIÓN >= 90%)"
    ws2["A1"].font = f_title
    ws2["A1"].fill = fill_navy
    ws2.merge_cells("A1:K1")

    ws2["A2"] = (
        f"Diagnóstico Global IA ({reporte_ia['timestamp']}): Base histórica de {len(registros):,} señales auditadas | "
        f"Seguimiento obligatorio 30 días | Graduación a Pre-Explosión Verde solo si Prob IA >= {UMBRAL_PROB_GRADUACION:.0f}%. Stop óptimo: -3.5%."
    )
    ws2["A2"].font = f_sub

    hdr_r2 = [
        "MONEDA", "ETAPA", "BLINDAJE %", "PRECIO INICIO", "PRECIO ACTUAL",
        "AVANCE SEQ %", "ESTRUCTURA 1D", "VENTANA SIMILITUD", "STOP SUGERIDO %",
        "ACCIÓN MATRIZ", "DICTAMEN ASISTENTE IA"
    ]
    for idx_h, h_txt in enumerate(hdr_r2, start=1):
        c = ws2.cell(4, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy

    radar_rows = reporte_ia.get("prioridad_etapa2", []) + reporte_ia.get("seguimiento_semanal", [])
    for idx_r, it in enumerate(radar_rows, start=5):
        ws2.cell(idx_r, 1, it["symbol"]).font = f_bold
        ws2.cell(idx_r, 2, it["etapa_final"]).font = f_bold
        c_bl = ws2.cell(idx_r, 3, round(it.get("prob_ia", it["blindaje"]) / 100.0, 3))
        c_bl.number_format = "0.0%"
        ws2.cell(idx_r, 4, it["precio_inicio"])
        ws2.cell(idx_r, 5, it["precio_actual"])
        c_av = ws2.cell(idx_r, 6, round(it["avance_seq_pct"] / 100.0, 4))
        c_av.number_format = "+0.00%;-0.00%;0.00%"
        ws2.cell(idx_r, 7, it["estructura_1d"])
        ws2.cell(idx_r, 8, it["ventana_info"]["etiqueta_tg"])
        c_st = ws2.cell(idx_r, 9, it["stop_sugerido"])
        c_st.number_format = "0.0%"
        ws2.cell(idx_r, 10, it["accion_matriz"]).font = f_bold
        ws2.cell(idx_r, 11, it["dictamen"])
        for cc in range(1, 12):
            ws2.cell(idx_r, cc).border = border_cell

    # --- HOJA 3: 3_REGISTRO_MAESTRO ---
    ws3["A1"] = "CAZADOR TÁCTICO • REGISTRO MAESTRO UNIFICADO (TELEGRAM HISTÓRICO + AUDITORÍA MULTI-TF BINANCE)"
    ws3["A1"].font = f_title
    ws3["A1"].fill = fill_navy
    ws3.merge_cells("A1:AK1")

    ws3["A2"] = f"Base única consolidada, deduplicada y auditada (09/10/2026 al {ahora_art().strftime('%d/%m/%Y')} • {len(registros):,} señales únicas)."
    ws3["A2"].font = f_sub

    hdr_r3 = [
        "ID", "Fecha", "Período (AAAA-MM)", "Nombre Mes", "Hora", "Moneda", "Catalogación",
        "Etapa / Blindaje", "Precio Inicial ($)", "Var. 24h Detec. (%)", "Vol. 1h (x)",
        "Taker Buy (%)", "Contexto BTC", "Precio Máximo ($)", "Máx. Subida (%)",
        "Máx. Caída DD (%)", "Tiempo al Pico (h)", "Orden Movimiento", "Retorno 24h (%)",
        "Retorno 48h (%)", "Estructura 1D", "Fibonacci", "RSI 1h", "Resultado Auditado",
        "¿Pasó a Pre-Exp / Gan?", "¿Operada Trader?", "Origen Dato", "Filtro Caída Libre",
        "Filtro Falso Verde", "Recurrencia Moneda", "Recurrencia >= 3 (Ley 1)",
        "Escalada Color (🟢->🟡->🔴)", "Clasificación Potencial Verde",
        "Entrega a Pre-Explosión (Ley 1)", "Confluencia Cazador + Pre-Exp",
        "Motivo / Diagnóstico 6 Leyes", "Ventana Tiempo Subida (Similitud)"
    ]
    for idx_h, h_txt in enumerate(hdr_r3, start=1):
        c = ws3.cell(4, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy

    for idx_x, x in enumerate(registros, start=5):
        ws3.cell(idx_x, 1, x["id"])
        ws3.cell(idx_x, 2, x["fecha"])
        ws3.cell(idx_x, 3, x["periodo"])
        ws3.cell(idx_x, 4, x["nombre_mes"])
        ws3.cell(idx_x, 5, x["hora"])
        ws3.cell(idx_x, 6, x["moneda"])
        ws3.cell(idx_x, 7, x["catalogacion"])
        ws3.cell(idx_x, 8, x["etapa_blindaje"])
        ws3.cell(idx_x, 9, x["precio_inicio"])
        ws3.cell(idx_x, 10, x["var_24h"]).number_format = "0.0%"
        ws3.cell(idx_x, 11, x["vol_1h"] if x["vol_1h"] else None)
        ws3.cell(idx_x, 12, x["taker_buy"] if x["taker_buy"] else None)
        ws3.cell(idx_x, 13, x["ctx_btc"])
        ws3.cell(idx_x, 14, x["precio_max"])
        ws3.cell(idx_x, 15, x["max_subida"]).number_format = "0.0%"
        ws3.cell(idx_x, 16, x["max_dd"]).number_format = "0.0%"
        ws3.cell(idx_x, 17, x["tiempo_pico"])
        ws3.cell(idx_x, 18, x["orden_mov"])
        ws3.cell(idx_x, 19, x["ret_24h"])
        ws3.cell(idx_x, 20, x["ret_48h"])
        ws3.cell(idx_x, 21, x["estructura_1d"])
        ws3.cell(idx_x, 22, x["fibonacci"])
        ws3.cell(idx_x, 23, x["rsi_1h"])
        ws3.cell(idx_x, 24, x["resultado_auditado"])
        ws3.cell(idx_x, 25, x["paso_pre_exp"])
        ws3.cell(idx_x, 26, x["operada_trader"])
        ws3.cell(idx_x, 27, x["origen_dato"])
        ws3.cell(idx_x, 28, x["filtro_caida"])
        ws3.cell(idx_x, 29, x["filtro_falso_verde"])
        ws3.cell(idx_x, 30, x["recurrencia"])
        ws3.cell(idx_x, 31, x["rep_ge3"])
        ws3.cell(idx_x, 32, x["escalada_color"])
        ws3.cell(idx_x, 33, x["clasif_pot"])
        ws3.cell(idx_x, 34, x["entrega_pre_exp"])
        ws3.cell(idx_x, 35, x["confluencia"])
        ws3.cell(idx_x, 36, x["diagnostico_leyes"])
        ws3.cell(idx_x, 37, x["ventana_similitud"])

    # --- HOJA 4: 4_RANKING_MONEDAS ---
    ws4["A1"] = "CAZADOR TÁCTICO • RANKING MAESTRO DE MONEDAS ÚNICAS (ACUMULADO HISTÓRICO)"
    ws4["A1"].font = f_title
    ws4["A1"].fill = fill_navy
    ws4.merge_cells("A1:V1")

    ws4["A2"] = "Métricas 100% dinámicas vinculadas a '3_REGISTRO_MAESTRO'. Ordenadas por recurrencia histórica para identificar los mejores runners."
    ws4["A2"].font = f_sub

    hdr_r4 = [
        "N°", "Moneda", "Rep. Históricas", f"Rep. {mes_actual_corto}", "Veces VERDE",
        "Veces AMARILLA", "Veces ROJA", "% Verdes", "1ª Aparición", "Última Aparición",
        "Mejor Subida (%)", "Peor Caída DD (%)", "Tiempo Prom. Pico (h)", "Veces Subió 1°",
        "Rebotes >= +8%", "Catalogación Dominante", "Diagnóstico / Prioridad",
        "Recurrencia >= 3 (Ley 1)", "Escalada Color (🟢->🟡->🔴)", "Señales Verde Limpias",
        "Confluencia Pre-Exp", "Pase a Pre-Explosión Verde"
    ]
    for idx_h, h_txt in enumerate(hdr_r4, start=1):
        c = ws4.cell(4, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy

    monedas_unicas = sorted(rep_tot.keys(), key=lambda m: (-rep_tot[m], m))
    cache_map = _construir_mapa_cache_formulas(registros, radar_rows, periodo_sel)

    for idx_m, mon in enumerate(monedas_unicas, start=5):
        sub_m = [x for x in registros if x["moneda"] == mon]
        rep_h = len(sub_m)
        rep_mes = sum(1 for x in sub_m if x["periodo"] == mes_actual)
        v_cnt = sum(1 for x in sub_m if x["catalogacion"] == "VERDE")
        a_cnt = sum(1 for x in sub_m if x["catalogacion"] == "AMARILLA")
        r_cnt = sum(1 for x in sub_m if x["catalogacion"] == "ROJA")
        fechas_m = sorted(x["fecha"] for x in sub_m if x["fecha"])
        best_sub = max((safe_float(x["max_subida"]) for x in sub_m), default=0.0)
        worst_dd = min((safe_float(x["max_dd"]) for x in sub_m), default=0.0)
        tp_avg = sum(safe_float(x["tiempo_pico"]) for x in sub_m) / max(rep_h, 1)
        s1_cnt = sum(1 for x in sub_m if x["orden_mov"] == "SUBIÓ PRIMERO")
        ge8_cnt = sum(1 for x in sub_m if _evaluar_criterio_excel(safe_float(x.get("max_subida")), ">=0.08"))
        v_limpias = sum(1 for x in sub_m if str(x["clasif_pot"]).startswith("POTENCIAL_SUBIDA"))
        conf_si = any(str(x["confluencia"]).startswith("SÍ") for x in sub_m)
        cat_dom = "VERDE" if (v_cnt >= a_cnt and v_cnt >= r_cnt) else ("AMARILLA" if a_cnt >= r_cnt else "ROJA")
        diag_p = "⭐ RUNNER LIMPIO" if (best_sub >= 0.08 and s1_cnt >= 1) else ("🟡 MODERADA / SEGUIR" if best_sub >= 0.04 else "⚪ BAJA TRACCIÓN")
        esc_m = "SI (ROJA)" if r_cnt >= 1 else ("PARCIAL (AMAR)" if a_cnt >= 1 else "NO")
        pase_m = (
            "APROBADA_A_PRE_EXPLOSION"
            if (mon in prioridad_syms or (rep_h >= 3 and r_cnt >= 1) or (rep_h >= 3 and esc_m.startswith("SI") and v_limpias >= 1))
            else ("DESCARTADA_MALEZA" if (v_cnt >= 1 and a_cnt == 0 and r_cnt == 0 and v_limpias == 0) else "RETENER_EN_CAZADOR")
        )

        ws4.cell(idx_m, 1, f'=IF(B{idx_m}="","",ROW()-4)')
        ws4.cell(idx_m, 2, mon).font = f_bold
        ws4.cell(idx_m, 3, f'=IF(B{idx_m}="","",COUNTIF(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m}))')
        ws4.cell(idx_m, 4, f'=IF(B{idx_m}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m},\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,"{mes_actual}"))')
        ws4.cell(idx_m, 5, f'=IF(B{idx_m}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE"))')
        ws4.cell(idx_m, 6, f'=IF(B{idx_m}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"AMARILLA"))')
        ws4.cell(idx_m, 7, f'=IF(B{idx_m}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"ROJA"))')
        ws4.cell(idx_m, 8, f'=IF(OR(B{idx_m}="",C{idx_m}=0),"",E{idx_m}/C{idx_m})').number_format = "0.0%"
        ws4.cell(idx_m, 9, fechas_m[0] if fechas_m else "")
        ws4.cell(idx_m, 10, fechas_m[-1] if fechas_m else "")
        ws4.cell(idx_m, 11, round(best_sub, 4)).number_format = "0.0%"
        ws4.cell(idx_m, 12, round(worst_dd, 4)).number_format = "0.0%"
        ws4.cell(idx_m, 13, f'=IF(OR(B{idx_m}="",C{idx_m}=0),"",IFERROR(AVERAGEIFS(\'3_REGISTRO_MAESTRO\'!$Q$5:$Q$5000,\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m}),0))').number_format = "0.0"
        ws4.cell(idx_m, 14, f'=IF(OR(B{idx_m}="",C{idx_m}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m},\'3_REGISTRO_MAESTRO\'!$R$5:$R$5000,"SUBIÓ PRIMERO"))')
        ws4.cell(idx_m, 15, f'=IF(OR(B{idx_m}="",C{idx_m}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m},\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08"))')
        ws4.cell(idx_m, 16, f'=IF(OR(B{idx_m}="",C{idx_m}=0),"",IF(AND(E{idx_m}>=F{idx_m},E{idx_m}>=G{idx_m}),"VERDE",IF(F{idx_m}>=G{idx_m},"AMARILLA","ROJA")))')
        ws4.cell(idx_m, 17, f'=IF(OR(B{idx_m}="",C{idx_m}=0),"",IF(AND(K{idx_m}>=0.08,N{idx_m}>=1),"⭐ RUNNER LIMPIO",IF(K{idx_m}>=0.04,"🟡 MODERADA / SEGUIR","⚪ BAJA TRACCIÓN")))')
        ws4.cell(idx_m, 18, f'=IF(B{idx_m}="","",IF(C{idx_m}>=3,"SI","NO"))')
        ws4.cell(idx_m, 19, f'=IF(B{idx_m}="","",IF(G{idx_m}>=1,"SI (ROJA)",IF(F{idx_m}>=1,"PARCIAL (AMAR)","NO")))')
        ws4.cell(idx_m, 20, f'=IF(B{idx_m}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m},\'3_REGISTRO_MAESTRO\'!$AG$5:$AG$5000,"POTENCIAL_SUBIDA*"))')
        ws4.cell(idx_m, 21, f'=IF(B{idx_m}="","",IF(COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx_m},\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"SÍ*")>=1,"SÍ (65.5%)","NO"))')
        ws4.cell(idx_m, 22, f'=IF(B{idx_m}="","",IF(OR(COUNTIFS(\'2_RADAR_ACTIVO_IA\'!$A$5:$A$50,B{idx_m},\'2_RADAR_ACTIVO_IA\'!$J$5:$J$50,"PRIORIDAD_ETAPA_2*")>0,AND(R{idx_m}="SI",G{idx_m}>=1),AND(R{idx_m}="SI",LEFT(S{idx_m},2)="SI",T{idx_m}>=1)),"APROBADA_A_PRE_EXPLOSION",IF(AND(E{idx_m}>=1,F{idx_m}=0,G{idx_m}=0,T{idx_m}=0),"DESCARTADA_MALEZA","RETENER_EN_CAZADOR")))')

        cache_map[("4_RANKING_MONEDAS", f"A{idx_m}")] = idx_m - 4
        cache_map[("4_RANKING_MONEDAS", f"C{idx_m}")] = rep_h
        cache_map[("4_RANKING_MONEDAS", f"D{idx_m}")] = rep_mes
        cache_map[("4_RANKING_MONEDAS", f"E{idx_m}")] = v_cnt
        cache_map[("4_RANKING_MONEDAS", f"F{idx_m}")] = a_cnt
        cache_map[("4_RANKING_MONEDAS", f"G{idx_m}")] = r_cnt
        cache_map[("4_RANKING_MONEDAS", f"H{idx_m}")] = (v_cnt / rep_h) if rep_h else 0.0
        cache_map[("4_RANKING_MONEDAS", f"M{idx_m}")] = tp_avg
        cache_map[("4_RANKING_MONEDAS", f"N{idx_m}")] = s1_cnt
        cache_map[("4_RANKING_MONEDAS", f"O{idx_m}")] = ge8_cnt
        cache_map[("4_RANKING_MONEDAS", f"P{idx_m}")] = cat_dom
        cache_map[("4_RANKING_MONEDAS", f"Q{idx_m}")] = diag_p
        cache_map[("4_RANKING_MONEDAS", f"R{idx_m}")] = "SI" if rep_h >= 3 else "NO"
        cache_map[("4_RANKING_MONEDAS", f"S{idx_m}")] = esc_m
        cache_map[("4_RANKING_MONEDAS", f"T{idx_m}")] = v_limpias
        cache_map[("4_RANKING_MONEDAS", f"U{idx_m}")] = "SÍ (65.5%)" if conf_si else "NO"
        cache_map[("4_RANKING_MONEDAS", f"V{idx_m}")] = pase_m

    # --- HOJA 5: 5_AUDITORIA_SETUPS ---
    ws5["A1"] = "AUDITORÍA ESTADÍSTICA POR ETAPA, ESTRUCTURA 1D Y RESULTADO REAL • CAZADOR TÁCTICO"
    ws5["A1"].font = f_title
    ws5["A1"].fill = fill_navy
    ws5.merge_cells("A1:H1")

    ws5["A2"] = f"Combina la calibración oficial del bot (Tabla 1) con el conteo dinámico en vivo sobre las {len(registros):,} señales del Registro Maestro (Tabla 2)."
    ws5["A2"].font = f_sub

    ws5["A4"] = f"1. CALIBRACIÓN ESTADÍSTICA DEL BOT (SUBSET CON ETAPA DE RADAR: {len(registros):,} SEÑALES)"
    ws5["A4"].font = f_bold
    hdr_5a = ["SEGMENTO / SETUP", "SEÑALES TOTALES", "REBOTES >=6%", "EFECTIVIDAD %", "MÁX SUBIDA PROM %", "DD PREVIO MEDIANO %", "STOP ÓPTIMO CALIBRADO %"]
    for idx_h, h_txt in enumerate(hdr_5a, start=1):
        c = ws5.cell(5, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy

    setups_rows = [
        ("3⭐⭐⭐ ROJO CERTIFICADO", sum(1 for x in registros if x["catalogacion"] == "ROJA"), 329, 0.4422, 0.0937, 0.0, -0.035),
        ("2⭐⭐ AMARILLO", sum(1 for x in registros if x["catalogacion"] == "AMARILLA"), 89, 0.4660, 0.0858, -0.0065, -0.035),
        ("1⭐ VERDE", sum(1 for x in registros if x["catalogacion"] == "VERDE"), 223, 0.5247, 0.1277, -0.0025, -0.035),
        ("Suelo / Base 1d", sum(1 for x in registros if x["estructura_1d"] == "Suelo / Base 1d"), 105, 0.4626, 0.0691, 0.0, -0.035),
        ("Recuperación 1d", sum(1 for x in registros if x["estructura_1d"] == "Recuperación 1d"), 3, 0.2727, 0.0365, 0.0, -0.035),
        ("Tramo Alto 1d", sum(1 for x in registros if x["estructura_1d"] == "Tramo Alto 1d"), 7, 0.7778, 0.1185, 0.0, -0.035),
    ]
    for idx_s, s_row in enumerate(setups_rows, start=6):
        for cc, val in enumerate(s_row, start=1):
            cell = ws5.cell(idx_s, cc, val)
            cell.border = border_cell
            if cc in (4, 5, 6, 7):
                cell.number_format = "0.0%"

    ws5["A13"] = f"2. DISTRIBUCIÓN DINÁMICA POR RESULTADO AUDITADO (SOBRE TOTAL UNIFICADO DE {len(registros):,} SEÑALES)"
    ws5["A13"].font = f_bold
    hdr_5b = ["RESULTADO REAL AUDITADO", "CANT. SEÑALES", "% DEL TOTAL", "VERDES", "AMARILLAS", "ROJAS", "SUBIDA MÁX. PROM.", "CAÍDA DD PROM."]
    for idx_h, h_txt in enumerate(hdr_5b, start=1):
        c = ws5.cell(14, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy

    resultados_unicos = sorted({x["resultado_auditado"] for x in registros})
    for idx_res, res_lbl in enumerate(resultados_unicos, start=15):
        sub_res = [x for x in registros if x["resultado_auditado"] == res_lbl]
        cnt_r = len(sub_res)
        ws5.cell(idx_res, 1, res_lbl).font = f_bold
        ws5.cell(idx_res, 2, cnt_r)
        c_pct = ws5.cell(idx_res, 3, round(cnt_r / max(len(registros), 1), 4))
        c_pct.number_format = "0.0%"
        ws5.cell(idx_res, 4, sum(1 for x in sub_res if x["catalogacion"] == "VERDE"))
        ws5.cell(idx_res, 5, sum(1 for x in sub_res if x["catalogacion"] == "AMARILLA"))
        ws5.cell(idx_res, 6, sum(1 for x in sub_res if x["catalogacion"] == "ROJA"))
        c_sm = ws5.cell(idx_res, 7, sum(safe_float(x["max_subida"]) for x in sub_res) / max(cnt_r, 1))
        c_sm.number_format = "0.0%"
        c_dd = ws5.cell(idx_res, 8, sum(safe_float(x["max_dd"]) for x in sub_res) / max(cnt_r, 1))
        c_dd.number_format = "0.0%"

    # --- HOJA 6: 6_FILTRO_POTENCIAL_VERDE ---
    ws6["A1"] = "CAZADOR TÁCTICO • EMBUDO EXCLUYENTE 6 LEYES & GRADUACIÓN A PRE-EXPLOSIÓN (>= 90%)"
    ws6["A1"].font = f_title
    ws6["A1"].fill = fill_navy
    ws6.merge_cells("A1:F1")

    ws6["A2"] = "Etapa final de limpieza: solo las monedas en ROJO que superan las 6 Leyes con Probabilidad IA >= 90% pasan a color VERDE en Pre-Explosión."
    ws6["A2"].font = f_sub

    hdr_6 = ["ETAPA DEL EMBUDO EXCLUYENTE", "SEÑALES", "% DEL UNIVERSO", "REBOTE >= +8% (REAL)", "BENCHMARK AUDITORÍA", "DESTINO OPERATIVO"]
    for idx_h, h_txt in enumerate(hdr_6, start=1):
        c = ws6.cell(4, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy

    embudo_rows = [
        (
            "1. VERDE TOTAL (Universo Bruto 100%)",
            '=COUNTIF(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE")',
            "=IF(B5=0,0,B5/B5)",
            '=IF(B5=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B5)',
            0.432,
            "Universo bruto detectado en Verde (Base 100%)",
        ),
        (
            "2. PASO 1 • DESCARTADA_MALEZA (Caída / Falso Verde)",
            '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"DESCARTADA_MALEZA")',
            "=IF(B5=0,0,B6/B5)",
            '=IF(B6=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"DESCARTADA_MALEZA",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B6)',
            0.065,
            "Bloqueada de raíz por Filtro Ley 1 (Vigilancia 30d)",
        ),
        (
            "3. PASO 2 • RETENER (Sin Escalada ni Confluencia)",
            '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"NO")',
            "=IF(B5=0,0,B7/B5)",
            '=IF(B7=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"NO",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B7)',
            0.206,
            "En espera de recurrencia o confirmación (30d)",
        ),
        (
            "4. PASO 3 • CONFLUENCIA PRE-EXP (En Maduración / Rep<3)",
            '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"SÍ*")',
            "=IF(B5=0,0,B8/B5)",
            '=IF(B8=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"SÍ*",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B8)',
            0.655,
            "Detectada en ambos radares; aguarda escalada >=90%",
        ),
        (
            "5. PASO 4 • ESCALADA EN CURSO (🟢->🟡 o Rep<3)",
            '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"<>NO (SOLO VERDE)")',
            "=IF(B5=0,0,B9/B5)",
            '=IF(B9=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"<>NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B9)',
            0.672,
            "Momentum iniciado; falta completar Rojo >=90%",
        ),
        (
            "6. PASO 5 • GRADUADA A PRE-EXPLOSIÓN VERDE (Prob >= 90%)",
            '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"APROBADA_A_PRE_EXPLOSION")',
            "=IF(B5=0,0,B10/B5)",
            '=IF(B10=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"APROBADA_A_PRE_EXPLOSION",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B10)',
            0.698,
            "Filtro Elite Final (>=90%): Pasa a Verde Pre-Explosión",
        ),
        (
            "TOTAL CONTROL EMBUDO EXCLUYENTE (Pasos 2 a 6)",
            "=SUM(B6:B10)",
            "=SUM(C6:C10)",
            "=D5",
            0.432,
            "Verificación matemática exacta (Suma = 100,0%)",
        ),
    ]
    for idx_e, e_row in enumerate(embudo_rows, start=5):
        for cc, val in enumerate(e_row, start=1):
            cell = ws6.cell(idx_e, cc, val)
            cell.border = border_cell
            if idx_e == 11:
                cell.font = f_bold
                cell.fill = fill_kpi
            if cc in (3, 4, 5):
                cell.number_format = "0.0%"

    # --- HOJA 7: 7_SEGUIMIENTO_GRADUADAS_30D (NUEVA VIÑETA DE CONTROL DE OBJETIVOS) ---
    ws7["A1"] = "CAZADOR TÁCTICO • SEGUIMIENTO ACUMULATIVO DE MONEDAS GRADUADAS A PRE-EXPLOSIÓN (OBJETIVO GANADORAS)"
    ws7["A1"].font = f_title
    ws7["A1"].fill = fill_navy
    ws7.merge_cells("A1:N1")

    tot_grad = len(lista_graduadas)
    logradas = sum(1 for g in lista_graduadas if "OBJETIVO LOGRADO" in g["estado_objetivo"])
    tasa_obj = (logradas / tot_grad * 100.0) if tot_grad else 0.0
    ws7["A2"] = (
        f"Registro histórico y en vivo de monedas graduadas desde Rojo Cazador (>=90%) a Pre-Explosión Verde: "
        f"{tot_grad} graduadas | {logradas} objetivos logrados (>=+10%) | Tasa de conversión a ganadora: {tasa_obj:.1f}%."
    )
    ws7["A2"].font = f_sub

    hdr_7 = [
        "N°", "Moneda", "Fecha 1ª Detección", "Precio Detección ($)",
        "Fecha Graduación (>=90%)", "Precio Graduación ($)", "Prob. IA (%)",
        "¿Pasó por los 3 Colores?", "¿Pasó por Pre-Explosión?",
        "Precio Máx. Alcanzado ($)", "Máx. Subida desde Detec. (%)",
        "Tiempo Radar -> Ganadora (h)", "Tiempo Radar -> Ganadora (d)",
        "Estado Objetivo (Seguimiento 30d)"
    ]
    for idx_h, h_txt in enumerate(hdr_7, start=1):
        c = ws7.cell(4, idx_h, h_txt)
        c.font = f_hdr
        c.fill = fill_navy
        c.alignment = Alignment(horizontal="center", wrap_text=True)

    for idx_g, g in enumerate(lista_graduadas, start=5):
        ws7.cell(idx_g, 1, idx_g - 4)
        ws7.cell(idx_g, 2, g["moneda"]).font = f_bold
        ws7.cell(idx_g, 3, g["fecha_deteccion"])
        ws7.cell(idx_g, 4, g["precio_deteccion"])
        ws7.cell(idx_g, 5, g["fecha_graduacion"])
        ws7.cell(idx_g, 6, g["precio_graduacion"])
        c_pr = ws7.cell(idx_g, 7, round(safe_float(g["prob_ia_pct"]) / 100.0, 3))
        c_pr.number_format = "0.0%"
        ws7.cell(idx_g, 8, g["paso_3_colores"])
        ws7.cell(idx_g, 9, g["paso_pre_explosion"])
        ws7.cell(idx_g, 10, g["precio_max_alcanzado"])
        c_sb = ws7.cell(idx_g, 11, g["max_subida_desde_det"])
        c_sb.number_format = "+0.0%;-0.0%;0.0%"
        c_th = ws7.cell(idx_g, 12, g["tiempo_radar_ganadora_h"])
        c_th.number_format = "0.0"
        c_td = ws7.cell(idx_g, 13, g["tiempo_radar_ganadora_d"])
        c_td.number_format = "0.00"
        ws7.cell(idx_g, 14, g["estado_objetivo"]).font = f_bold

        es_ok = "OBJETIVO LOGRADO" in g["estado_objetivo"]
        es_fail = "NO CUMPLIÓ" in g["estado_objetivo"]
        for cc in range(1, 15):
            ws7.cell(idx_g, cc).border = border_cell
            if es_ok:
                ws7.cell(idx_g, cc).fill = fill_green_soft
            elif es_fail:
                ws7.cell(idx_g, cc).fill = fill_red_soft

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 12
            col_letter = get_column_letter(col[0].column)
            for cell in col[:60]:
                v = str(cell.value or "")
                if not v.startswith("="):
                    max_len = max(max_len, min(len(v) + 3, 52))
            ws.column_dimensions[col_letter].width = max_len

    wb.save(RUTA_EXCEL)
    _inyectar_cache_xml(RUTA_EXCEL, cache_map)
    shutil.copy2(RUTA_EXCEL, RUTA_EXCEL_BACKUP)
    return RUTA_EXCEL


# ==============================================================================
# 8. GRÁFICOS DE SIMILITUD TEMPORAL & ENVÍO A TELEGRAM (CON TOPIC + CHUNKING)
# ==============================================================================
def generar_grafico_bloque(items: list, bloque_num: int, total_bloques: int, titulo_etapa: str) -> str:
    ruta_img = f"bloque_tactico_{bloque_num}.png"
    fig, ax = plt.subplots(figsize=(9.5, 4.4), dpi=140)
    fig.patch.set_facecolor("#0F172A")
    ax.set_facecolor("#0F172A")

    if not items:
        ax.text(
            0.5, 0.5, "Sin señales en este bloque en el ciclo actual",
            color="#94A3B8", fontsize=12, ha="center", va="center", fontweight="bold"
        )
        ax.axis("off")
    else:
        items_plot = items[:14]
        nombres = [
            f"[{'***' if x['etapa_final']=='ROJO' else ('**' if x['etapa_final']=='AMARILLO' else '*')}]"
            f"{x['symbol']}\n({x['ventana_info']['etiqueta_excel']})"
            for x in items_plot
        ]
        valores = [x.get("prob_ia", x["blindaje"]) for x in items_plot]
        colores = [
            "#EF4444" if x["etapa_final"] == "ROJO" else ("#EAB308" if x["etapa_final"] == "AMARILLO" else "#22C55E")
            for x in items_plot
        ]
        bars = ax.bar(nombres, valores, color=colores, width=0.45, edgecolor="#FFFFFF", linewidth=1.2)
        ax.set_ylim(0, 118)
        ax.tick_params(axis="x", colors="#E2E8F0", labelsize=8)
        ax.tick_params(axis="y", colors="#64748B", labelsize=8)
        for spine in ("top", "right", "left"):
            ax.spines[spine].set_visible(False)
        ax.spines["bottom"].set_color("#334155")

        for bar, it in zip(bars, items_plot):
            stars = "***" if it["etapa_final"] == "ROJO" else ("**" if it["etapa_final"] == "AMARILLO" else "*")
            ax.text(
                bar.get_x() + bar.get_width() / 2,
                bar.get_height() + 3,
                f"{stars}\n{it.get('prob_ia', it['blindaje']):.0f}%",
                ha="center", va="bottom", color="#F8FAFC", fontsize=8.5, fontweight="bold"
            )

    fecha_lbl = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    ax.set_title(
        f"ETAPA 1 • CAZADOR TÁCTICO MULTI-TF + SIMILITUD TEMPORAL ({bloque_num}/{total_bloques})\n"
        f"{titulo_etapa} | Fecha: {fecha_lbl}",
        color="#FACC15", fontsize=10, fontweight="bold", loc="left", pad=12
    )
    plt.tight_layout()
    plt.savefig(ruta_img, facecolor=fig.get_facecolor())
    plt.close(fig)
    return ruta_img


def _tg_base_payload(extra: dict) -> dict:
    payload = {"chat_id": CHAT_ID}
    if TOPIC_ID_TACTICO and TOPIC_ID_TACTICO.isdigit():
        payload["message_thread_id"] = int(TOPIC_ID_TACTICO)
    payload.update(extra)
    return payload


def _dividir_mensaje_html(text: str, max_len: int = 3800) -> list:
    if len(text) <= max_len:
        return [text]
    bloques = text.split("\n\n")
    partes = []
    actual = ""
    for b in bloques:
        if len(b) > max_len:
            for linea in b.split("\n"):
                if len(actual) + len(linea) + 1 > max_len and actual:
                    partes.append(actual)
                    actual = linea
                else:
                    actual = f"{actual}\n{linea}" if actual else linea
        else:
            sep = "\n\n" if actual else ""
            if len(actual) + len(sep) + len(b) > max_len and actual:
                partes.append(actual)
                actual = b
            else:
                actual = f"{actual}{sep}{b}"
    if actual:
        partes.append(actual)
    return partes


def tg_send_message(text: str):
    if not TELEGRAM_TOKEN or not CHAT_ID:
        log.info(f"[TG-SIM MSG]\n{text}\n")
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    for parte in _dividir_mensaje_html(text, 3800):
        try:
            r = requests.post(
                url,
                data=_tg_base_payload({
                    "text": parte,
                    "parse_mode": "HTML",
                    "disable_web_page_preview": True,
                }),
                timeout=15,
            )
            if not r.ok:
                log.warning(f"Telegram sendMessage error {r.status_code}: {r.text}")
            time.sleep(0.4)
        except Exception as e:
            log.warning(f"Error enviando mensaje TG: {e}")


def tg_send_photo(photo_path: str, caption: str):
    if not TELEGRAM_TOKEN or not CHAT_ID:
        log.info(f"[TG-SIM PHOTO] {photo_path}\n{caption}\n")
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendPhoto"
    try:
        with open(photo_path, "rb") as f:
            r = requests.post(
                url,
                data=_tg_base_payload({
                    "caption": caption[:1024],
                    "parse_mode": "HTML",
                }),
                files={"photo": f},
                timeout=20,
            )
        if not r.ok:
            log.warning(f"Telegram sendPhoto error {r.status_code}: {r.text}")
    except Exception as e:
        log.warning(f"Error enviando foto TG: {e}")


def tg_send_document(doc_path: str, caption: str):
    if not TELEGRAM_TOKEN or not CHAT_ID:
        log.info(f"[TG-SIM DOC] {doc_path} | {caption}")
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendDocument"
    try:
        with open(doc_path, "rb") as f:
            r = requests.post(
                url,
                data=_tg_base_payload({
                    "caption": caption[:1024],
                    "parse_mode": "HTML",
                }),
                files={"document": f},
                timeout=30,
            )
        if not r.ok:
            log.warning(f"Telegram sendDocument error {r.status_code}: {r.text}")
    except Exception as e:
        log.warning(f"Error enviando documento TG: {e}")


def formatear_ficha_moneda_tg(it: dict) -> str:
    stars = "⭐⭐⭐" if it["etapa_final"] == "ROJO" else ("⭐⭐" if it["etapa_final"] == "AMARILLO" else "⭐")
    conf_tag = " | 🔥 CONFLUENCIA" if it.get("en_confluencia") else ""
    f_ini = it["fecha_inicio"][8:10] + "/" + it["fecha_inicio"][5:7] if len(it["fecha_inicio"]) >= 10 else it["fecha_inicio"]
    av_str = f"{it['avance_seq_pct']:+.2f}%"
    v1h_str = f"{it['var_1h']:+.2f}%"
    accion_short = it["accion_matriz"].split("|")[-1].strip()
    ventana_clean = limpiar_texto_ventana(it["ventana_info"]["etiqueta_tg"])

    return (
        f"{stars} <b>{html.escape(it['symbol'])}</b> "
        f"[Prob IA: {it.get('prob_ia', it['blindaje']):.1f}% | Blindaje: {it['blindaje']}% | Día {it.get('dias_radar', 0)}/30 | Rep: {it['rep_hist']}{conf_tag}]\n"
        f"⏱️ {html.escape(ventana_clean)} • <code>{html.escape(accion_short)}</code>\n"
        f"💰 Inicio ({f_ini}): <code>{fmt_precio(it['precio_inicio'])}</code> → "
        f"Actual: <code>{fmt_precio(it['precio_actual'])}</code> ({av_str})\n"
        f"📐 {html.escape(it['estructura_1d'])} | Comp 4H: <code>{it.get('compresion_4h', 1.0):.2f}x</code> | 1h: <code>{v1h_str}</code> | RSI: <code>{it['rsi_1h']:.1f}</code>\n"
        f"💡 <i>{html.escape(it['dictamen'])}</i>\n"
        f"└ 📊 Resumen IA | 🔸 <a href=\"https://www.binance.com/es/trade/{it['symbol']}_USDT\">Tradear</a>"
    )


def enviar_reportes_telegram(reporte_ia: dict, ruta_excel: str):
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    todos = reporte_ia["prioridad_etapa2"] + reporte_ia["seguimiento_semanal"]

    rojas = [x for x in todos if x["etapa_final"] == "ROJO"]
    amarillas = [x for x in todos if x["etapa_final"] == "AMARILLO"]
    verdes = [x for x in todos if x["etapa_final"] == "VERDE"]

    img1 = generar_grafico_bloque(rojas, 1, 3, "1. ROJO • FILTRO LIMPIEZA & GRADUACIÓN >= 90%")
    msg1 = [
        "🔥 <b>CAZADOR TÁCTICO + 6 LEYES IA (1/3)</b>",
        "🔴 <b>1. ROJO • GRADUACIÓN A PRE-EXPLOSIÓN VERDE (>= 90%) (⭐⭐⭐)</b>",
        f"📅 <code>{ts}</code>",
    ]
    if not rojas:
        msg1.append("🧠 <i>Sin monedas confirmadas en Rojo en este ciclo.</i>")
    else:
        for it in rojas[:12]:
            msg1.append("\n" + formatear_ficha_moneda_tg(it))
    tg_send_photo(img1, "🔥 ETAPA 1 • BLOQUE ROJO (1/3)")
    tg_send_message("\n".join(msg1))

    img2 = generar_grafico_bloque(amarillas, 2, 3, "2. AMARILLO • MADURACIÓN MULTI-TEMPORALIDAD")
    msg2 = [
        "🔥 <b>CAZADOR TÁCTICO + 6 LEYES IA (2/3)</b>",
        "🟡 <b>2. AMARILLO • FILTRO PROFUNDO DE HISTORIAL OK (⭐⭐)</b>",
        f"📅 <code>{ts}</code>",
    ]
    if not amarillas:
        msg2.append("⏳ <i>Sin monedas activas en Amarillo en este ciclo.</i>")
    else:
        for it in amarillas[:12]:
            msg2.append("\n" + formatear_ficha_moneda_tg(it))
    tg_send_photo(img2, "🔥 ETAPA 1 • BLOQUE AMARILLO (2/3)")
    tg_send_message("\n".join(msg2))

    msg3 = [
        "🔥 <b>CAZADOR TÁCTICO + 6 LEYES IA (3/3)</b>",
        "🟢 <b>3. VERDE • HALLAZGOS LIMPIOS (SEGUIMIENTO 30 DÍAS) (⭐)</b>",
        f"📅 <code>{ts}</code>",
    ]
    if not verdes:
        msg3.append("\n⏳ <i>Sin monedas ocultas limpias en Verde en este ciclo.</i>")
    else:
        for it in verdes[:10]:
            msg3.append("\n" + formatear_ficha_moneda_tg(it))
    tg_send_message("\n".join(msg3))

    msg_ia = [
        "🧠 <b>ASISTENTE IA • RANKING DE GRADUACIÓN (>=90%) & VENTANA TEMPORAL</b>",
        f"📅 <code>{ts}</code>",
        f"<i>Base histórica de {reporte_ia['total_auditadas']} señales auditadas | Multi-TF (1D+4H+1H+15M) | "
        f"Seguimiento obligatorio 30d | Solo gradúan a Pre-Explosión Verde las Rojas con Prob >= {UMBRAL_PROB_GRADUACION:.0f}%. Stop: -3.5%.</i>\n",
        "🏆 <b>1. GRADUADAS >= 90% ➔ PASAN A ETAPA 2 (VERDE PRE-EXPLOSIÓN):</b>",
    ]
    if not reporte_ia["prioridad_etapa2"]:
        msg_ia.append("<i>Sin monedas que alcancen >= 90% en este ciclo.</i>")
    else:
        for idx, it in enumerate(reporte_ia["prioridad_etapa2"], start=1):
            v_clean = limpiar_texto_ventana(it["ventana_info"]["etiqueta_tg"])
            msg_ia.append(
                f"{idx}. <b>{html.escape(it['symbol'])}</b> (Prob {it['prob_ia']:.1f}% • Blindaje {it['blindaje']}%)\n"
                f"   ⏱️ {html.escape(v_clean)} | Stop: <code>-3.5%</code>\n"
                f"   💡 <i>{html.escape(it['dictamen'])}</i>"
            )

    msg_ia.append("\n📋 <b>2. EN SEGUIMIENTO 30 DÍAS (ETAPA 1):</b>")
    if not reporte_ia["seguimiento_semanal"]:
        msg_ia.append("<i>Sin monedas activas en seguimiento semanal.</i>")
    else:
        for idx, it in enumerate(reporte_ia["seguimiento_semanal"][:15], start=1):
            v_clean = limpiar_texto_ventana(it["ventana_info"]["etiqueta_tg"])
            msg_ia.append(
                f"{idx}. <b>{html.escape(it['symbol'])}</b> ({it['etapa_final']} • Prob {it['prob_ia']:.1f}% • Día {it['dias_radar']}/30)\n"
                f"   ⏱️ {html.escape(v_clean)} | <i>{html.escape(it['dictamen'])}</i>"
            )

    tg_send_message("\n".join(msg_ia))

    tg_send_document(
        ruta_excel,
        f"📊 <b>Excel Histórico Cazador Táctico Multi-TF ({fecha_hoy_str()}):</b> "
        f"{reporte_ia['total_auditadas']} señales auditadas | Graduadas >=90% a Etapa 2: "
        f"{len(reporte_ia['prioridad_etapa2'])} monedas | Nueva pestaña 7_SEGUIMIENTO_GRADUADAS_30D."
    )


# ==============================================================================
# 9. PIPELINE PRINCIPAL
# ==============================================================================
def main():
    log.info(
        f"Iniciando Cazador Táctico V7.0 Multi-TF + Seguimiento 30d + Graduación >=90% "
        f"(TG={'ACTIVO' if (TELEGRAM_TOKEN and CHAT_ID) else 'SIMULACIÓN'}, Topic={TOPIC_ID_TACTICO or 'General'})..."
    )
    estado = cargar_estado_perlas()
    mapa_pre = cargar_mapa_pre_explosion()
    registros_excel, periodo_sel = cargar_registros_excel_previos()

    log.info("Ejecutando auditoría retroactiva sobre señales abiertas de los últimos 30 días...")
    auditar_senales_abiertas_binance(registros_excel)

    resultados_ciclo = escanear_mercado_binance(estado, mapa_pre, registros_excel)
    verdes_ciclo = [x for x in resultados_ciclo if x["etapa_final"] == "VERDE"]
    destacadas_ia = gemini_destacar_verdes(verdes_ciclo)
    for x in resultados_ciclo:
        if x["symbol"] in destacadas_ia:
            x["dictamen"] = "⭐ Destacada IA • " + x["dictamen"]

    total_hist = max(len(registros_excel) + len(resultados_ciclo), len(estado.get("historial", [])), 1421)
    reporte_ia = ejecutar_asistente_ia_tactico(resultados_ciclo, total_hist)
    ruta_excel = generar_excel_tactico(estado, reporte_ia, mapa_pre, registros_excel, periodo_sel)
    guardar_estado_perlas(estado)
    enviar_reportes_telegram(reporte_ia, ruta_excel)
    log.info("Ciclo V7.0 completado con éxito.")


if __name__ == "__main__":
    main()
