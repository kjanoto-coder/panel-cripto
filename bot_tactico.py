#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETAPA 1 • CAZADOR TÁCTICO V7.2.4
- Blindaje de estructura en historial_perlas.json ('activas' y 'graduadas') para evitar KeyError
  al migrar desde versiones anteriores o recibir registros parciales.
- Blindaje de estructura en historial_ganadoras.json ('ganadoras') para evitar KeyError
  cuando el archivo es dict sin clave 'ganadoras', lista o estructura parcial.
- Corrección del evaluador de fórmulas XML para expresiones con división '/' y funciones anidadas
  (ej. =IF(B5=0,0,COUNTIFS(...)/B5)), con protección anti-recursión infinita (_depth y _visiting)
  para evitar RecursionError en GitHub Actions.
- Blindaje seguro en ordenamiento, hojas Excel, reporte JSON y envío a Telegram (Texto + Gráfico + Excel en hilo 4).
- Contrato unificado en reporte_ia_tactico.json ('prioridad_etapa2', 'seguimiento_semanal' y
  'top_oportunidades') para alimentar en cadena a Etapa 2 y Etapa 4 (Gestor Semanal + Resumen).
"""

import os
import re
import json
import math
import zipfile
import shutil
import tempfile
import xml.etree.ElementTree as ET
from datetime import datetime, timezone, timedelta
from collections import defaultdict

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ==============================================================================
# CONFIGURACIÓN GLOBAL • CAZADOR TÁCTICO V7.2.4 (ETAPA 1)
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))

TOPIC_TACTICO_OBJETIVO = 4
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TOPIC_ID_TACTICO = (os.getenv("TOPIC_ID_TACTICO") or str(TOPIC_TACTICO_OBJETIVO)).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()

ARCHIVO_HISTORIAL_PERLAS = "historial_perlas.json"
ARCHIVO_HISTORIAL_GANADORAS = "historial_ganadoras.json"
ARCHIVO_EXCEL_PRINCIPAL = "HISTORICO_CAZADOR_TACTICO.xlsx"
ARCHIVO_EXCEL_BACKUP = "HISTORICO_CAZADOR_TACTICO_BACKUP.xlsx"
ARCHIVO_EXCEL_MAESTRO_UNIFICADO = "CAZADOR_TACTICO_MAESTRO_UNIFICADO.xlsx"
ARCHIVO_REPORTE_JSON = "reporte_ia_tactico.json"

# Parámetros Operativos Calibrados (Manual General Etapa 1)
MAX_PRECIO_UNITARIO = 100.0          # Tope neutro de precio unitario ($100)
DIAS_SEGUIMIENTO_OBLIGATORIO = 30    # Ventana obligatoria de 30 días por moneda
UMBRAL_PROB_GRADUACION = 90.0        # Graduación a Pre-Explosión Verde solo >= 90%
STOP_OPTIMO_CALIBRADO = -0.035       # Stop calibrado (-3.5%)
OBJETIVO_GANADORA_PCT = 0.10         # +10% desde detección = Objetivo Ganadora

STABLECOINS_EXCLUIDAS = {
    "USDC", "FDUSD", "TUSD", "USDP", "DAI", "BUSD", "EURI", "USD1",
    "USDE", "USDS", "RLUSD", "PYUSD", "RWUSD", "USDT", "EUR", "AEUR",
    "GBP", "TRY", "BRL", "ARS", "BIDR", "IDRT", "UAH", "PLN", "RON", "ZAR"
}
SINTETICOS_EXCLUIDAS = {
    "PAXG", "XAUT", "WBTC", "WETH", "BETH", "WBETH", "STETH",
    "NVDAB", "SKHYB", "ANTB", "SPCXB", "KORUB", "TSLAB", "AAPLB", "MSFTB", "GOOGLB"
}
SUFIJOS_APALANCADOS = ("UP", "DOWN", "BULL", "BEAR")

CALIBRACION_OFICIAL = [
    ("3⭐⭐⭐ ROJO CERTIFICADO", 777, 329, 0.4422, 0.0937, 0.0000, -0.035),
    ("2⭐⭐ AMARILLO",          237,  89, 0.4660, 0.0858, -0.0065, -0.035),
    ("1⭐ VERDE",               446, 223, 0.5247, 0.1277, -0.0025, -0.035),
    ("Suelo / Base 1d",         286, 105, 0.4626, 0.0691, 0.0000, -0.035),
    ("Recuperación 1d",          13,   3, 0.2727, 0.0365, 0.0000, -0.035),
    ("Tramo Alto 1d",            16,   7, 0.7778, 0.1185, 0.0000, -0.035),
]

MESES_ES = {
    "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
    "05": "Mayo", "06": "Junio", "07": "Julio", "08": "Agosto",
    "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre"
}


# ==============================================================================
# UTILIDADES DE TIEMPO, RED, BLINDAJE DE DATOS Y PUREZA SPOT
# ==============================================================================
def ahora_art():
    return datetime.now(TZ_ART)


def _a_float(val, default=0.0):
    if val is None or isinstance(val, bool):
        return float(default)
    try:
        if isinstance(val, str):
            val = val.replace("%", "").strip()
        num = float(val)
        if math.isnan(num) or math.isinf(num):
            return float(default)
        return num
    except Exception:
        return float(default)


def _normalizar_catalogacion(exp: dict) -> str:
    if not isinstance(exp, dict):
        return "VERDE"
    raw = (
        exp.get("catalogacion")
        or exp.get("etapa")
        or exp.get("fase")
        or exp.get("semaforo")
        or "VERDE"
    )
    s = str(raw).strip().upper()
    if "ROJ" in s or "3⭐" in s:
        return "ROJA"
    if "AMARILL" in s or "2⭐" in s:
        return "AMARILLA"
    return "VERDE"


def _normalizar_prob_ia(exp: dict) -> float:
    if not isinstance(exp, dict):
        return 50.0
    for clave in ("prob_ia", "probabilidad_ia", "blindaje_pct", "score_ia", "probabilidad"):
        if clave in exp and exp[clave] is not None:
            v = _a_float(exp[clave], default=-1.0)
            if v >= 0.0:
                return round(v * 100.0 if 0.0 < v <= 1.0 else v, 1)
    return 50.0


def _normalizar_activa(mon_clave: str, exp: dict, fecha_default: str) -> dict:
    if not isinstance(exp, dict):
        exp = {}
    mon = str(exp.get("moneda") or exp.get("symbol") or mon_clave or "").replace("USDT", "").strip().upper()
    cat = _normalizar_catalogacion(exp)
    prob = _normalizar_prob_ia(exp)
    p_ini = _a_float(exp.get("precio_inicio") or exp.get("precio_ini"), default=0.0)
    p_act = _a_float(exp.get("precio_actual") or exp.get("precio"), default=p_ini)
    p_max = max(_a_float(exp.get("precio_max"), default=p_act), p_act, p_ini)
    dias_radar = int(_a_float(exp.get("dias_radar"), default=0))
    graduada = bool(exp.get("graduada")) if "graduada" in exp else (cat == "ROJA" and prob >= UMBRAL_PROB_GRADUACION)

    etapa_blindaje = exp.get("etapa_blindaje") or (
        "3⭐⭐⭐ ROJO CERTIFICADO" if cat == "ROJA"
        else ("2⭐⭐ AMARILLO" if cat == "AMARILLA" else "1⭐ VERDE")
    )

    accion_default = (
        "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO"
        if graduada
        else ("SEGUIMIENTO_SEMANAL | ROJO_FILTRO_90" if cat == "ROJA" else "SEGUIMIENTO_30D | MADURACION_ETAPA_1")
    )
    dictamen_default = (
        f"🛡️ Graduada a Pre-Explosión Verde ({etapa_blindaje} • Prob {prob:.1f}% >= 90%)"
        if graduada
        else f"⏳ {cat.title()} en Limpieza ({etapa_blindaje} • Prob {prob:.1f}% < 90% • Día {dias_radar}/30)"
    )

    exp["moneda"] = mon
    exp["fecha_inicio"] = str(exp.get("fecha_inicio") or exp.get("fecha_det") or fecha_default)[:10]
    exp["precio_inicio"] = p_ini
    exp["precio_actual"] = p_act
    exp["precio_max"] = p_max
    exp["dias_radar"] = dias_radar
    exp["prob_ia"] = prob
    exp["catalogacion"] = cat
    exp["etapa_blindaje"] = etapa_blindaje
    exp["estructura_1d"] = str(exp.get("estructura_1d") or "1d")
    exp["fib_30d"] = _a_float(exp.get("fib_30d"), default=0.5)
    exp["compresion_4h"] = _a_float(exp.get("compresion_4h"), default=1.0)
    exp["rsi_1h"] = _a_float(exp.get("rsi_1h"), default=50.0)
    exp["vol_ratio_1h"] = _a_float(exp.get("vol_ratio_1h"), default=1.0)
    exp["ob_ratio"] = _a_float(exp.get("ob_ratio"), default=1.0)
    exp["ventana"] = str(exp.get("ventana") or "2-4 días")
    exp["graduada"] = graduada
    exp["avance_seq"] = _a_float(
        exp.get("avance_seq"),
        default=((p_act - p_ini) / p_ini if p_ini > 0 else 0.0),
    )
    exp["accion_matriz"] = str(exp.get("accion_matriz") or accion_default)
    exp["dictamen"] = str(exp.get("dictamen") or dictamen_default)
    if not isinstance(exp.get("etapas_vistas"), list):
        exp["etapas_vistas"] = [cat]
    return exp


def cargar_y_blindar_historial_perlas(fecha_default: str) -> dict:
    raw = cargar_json(ARCHIVO_HISTORIAL_PERLAS, {})
    if not isinstance(raw, dict):
        raw = {}

    activas_out = {}
    graduadas_out = {}

    if "activas" in raw or "graduadas" in raw:
        act_src = raw.get("activas")
        grad_src = raw.get("graduadas")
        if isinstance(act_src, dict):
            for k, v in act_src.items():
                norm = _normalizar_activa(str(k), v, fecha_default)
                if norm["moneda"]:
                    activas_out[norm["moneda"]] = norm
        elif isinstance(act_src, list):
            for idx, v in enumerate(act_src):
                norm = _normalizar_activa(f"COIN_{idx}", v, fecha_default)
                if norm["moneda"]:
                    activas_out[norm["moneda"]] = norm

        if isinstance(grad_src, dict):
            for k, v in grad_src.items():
                norm = _normalizar_activa(str(k), v, fecha_default)
                norm["graduada"] = True
                if norm["moneda"]:
                    graduadas_out[norm["moneda"]] = norm
        elif isinstance(grad_src, list):
            for idx, v in enumerate(grad_src):
                norm = _normalizar_activa(f"COIN_{idx}", v, fecha_default)
                norm["graduada"] = True
                if norm["moneda"]:
                    graduadas_out[norm["moneda"]] = norm
    else:
        for k, v in raw.items():
            if isinstance(v, dict):
                norm = _normalizar_activa(str(k), v, fecha_default)
                if norm["moneda"]:
                    if norm.get("graduada"):
                        graduadas_out[norm["moneda"]] = norm
                    else:
                        activas_out[norm["moneda"]] = norm

    return {
        "ultima_actualizacion": str(raw.get("ultima_actualizacion") or fecha_default),
        "activas": activas_out,
        "graduadas": graduadas_out,
    }


def es_moneda_valida(base_asset: str, precio: float) -> bool:
    base = (base_asset or "").upper().strip()
    if not base or base in STABLECOINS_EXCLUIDAS or base in SINTETICOS_EXCLUIDAS:
        return False
    if any(base.endswith(suf) and len(base) > len(suf) + 1 for suf in SUFIJOS_APALANCADOS):
        return False
    if precio <= 0 or precio > MAX_PRECIO_UNITARIO:
        return False
    if 0.985 <= precio <= 1.015:
        return False
    return True


def binance_get(endpoint: str, params=None, timeout=12):
    urls = [
        f"https://api.binance.com{endpoint}",
        f"https://api1.binance.com{endpoint}",
        f"https://api2.binance.com{endpoint}",
        f"https://api3.binance.com{endpoint}",
    ]
    for url in urls:
        try:
            r = requests.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
        except Exception:
            continue
    return None


def cargar_json(ruta: str, default):
    if os.path.exists(ruta):
        try:
            with open(ruta, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return default


def guardar_json(ruta: str, data):
    with open(ruta, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# ==============================================================================
# MOTOR DE DATOS BINANCE (3 BANDAS + MULTI-TF 1D/4H/1H/15M + ORDER BOOK)
# ==============================================================================
def obtener_contexto_btc() -> str:
    data = binance_get("/api/v3/ticker/24hr", {"symbol": "BTCUSDT"})
    if not data:
        return "LATERAL"
    try:
        chg = float(data.get("priceChangePercent", 0))
        if chg >= 1.5:
            return "ALCISTA"
        if chg <= -1.5:
            return "BAJISTA"
        return "LATERAL"
    except Exception:
        return "LATERAL"


def escanear_universo_3_bandas():
    tickers = binance_get("/api/v3/ticker/24hr")
    if not isinstance(tickers, list):
        return []

    banda_a, banda_b, banda_c = [], [], []
    for t in tickers:
        sym = t.get("symbol", "")
        if not sym.endswith("USDT"):
            continue
        base = sym[:-4]
        try:
            precio = float(t.get("lastPrice", 0))
            vol_usdt = float(t.get("quoteVolume", 0))
            chg_24h = float(t.get("priceChangePercent", 0))
        except Exception:
            continue

        if not es_moneda_valida(base, precio):
            continue

        item = {
            "moneda": base,
            "symbol": sym,
            "precio": precio,
            "vol_24h": vol_usdt,
            "chg_24h": chg_24h,
        }

        if 15_000_000 <= vol_usdt <= 60_000_000 and -8.0 <= chg_24h <= 18.0:
            banda_a.append(item)
        elif 1_500_000 <= vol_usdt < 15_000_000 and -10.0 <= chg_24h <= 15.0:
            banda_b.append(item)
        elif 600_000 <= vol_usdt < 1_500_000 and -5.0 <= chg_24h <= 15.0:
            banda_c.append(item)

    banda_a.sort(key=lambda x: x["vol_24h"], reverse=True)
    banda_b.sort(key=lambda x: (abs(x["chg_24h"]), -x["vol_24h"]))
    banda_c.sort(key=lambda x: x["chg_24h"], reverse=True)

    seleccion = []
    vistos = set()
    for grupo, limite, etiqueta in [
        (banda_a, 15, "Banda A (Liquidez Media)"),
        (banda_b, 30, "Banda B (Fuera Radar)"),
        (banda_c, 15, "Banda C (Micro-Perlas)"),
    ]:
        cnt = 0
        for it in grupo:
            if it["moneda"] not in vistos:
                it["banda"] = etiqueta
                seleccion.append(it)
                vistos.add(it["moneda"])
                cnt += 1
                if cnt >= limite:
                    break
    return seleccion


def calcular_rsi(cierres, periodo=14):
    if len(cierres) < periodo + 1:
        return 50.0
    ganancias, perdidas = [], []
    for i in range(1, len(cierres)):
        diff = cierres[i] - cierres[i - 1]
        ganancias.append(max(diff, 0.0))
        perdidas.append(max(-diff, 0.0))
    avg_g = sum(ganancias[-periodo:]) / periodo
    avg_p = sum(perdidas[-periodo:]) / periodo
    if avg_p == 0:
        return 100.0
    rs = avg_g / avg_p
    return round(100.0 - (100.0 / (1.0 + rs)), 1)


def analizar_multi_tf(symbol: str, precio_actual: float):
    k1d = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "1d", "limit": 30})
    k4h = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "4h", "limit": 42})
    k1h = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "1h", "limit": 48})
    k15m = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "15m", "limit": 32})
    depth = binance_get("/api/v3/depth", {"symbol": symbol, "limit": 15})

    if not (k1d and k4h and k1h and k15m):
        return None

    highs_1d = [float(x[2]) for x in k1d]
    lows_1d = [float(x[3]) for x in k1d]
    max_30d = max(highs_1d)
    min_30d = min(lows_1d)
    rango_30d = max(max_30d - min_30d, 1e-12)
    fib_30d = round((precio_actual - min_30d) / rango_30d, 2)

    if fib_30d <= 0.28:
        estructura_1d = "Compresión Base 1d"
    elif fib_30d <= 0.48:
        estructura_1d = "Suelo / Base 1d"
    elif fib_30d <= 0.72:
        estructura_1d = "Recuperación 1d"
    else:
        estructura_1d = "Tramo Alto 1d"

    rangos_4h = [(float(x[2]) - float(x[3])) / max(float(x[4]), 1e-12) for x in k4h]
    prom_ant = sum(rangos_4h[:-6]) / max(len(rangos_4h[:-6]), 1)
    prom_rec = sum(rangos_4h[-6:]) / 6.0
    compresion_4h = round(prom_rec / max(prom_ant, 1e-9), 2)
    lows_4h = [float(x[3]) for x in k4h[-6:]]
    minimos_crecientes_4h = lows_4h[-1] >= lows_4h[0] and min(lows_4h[-3:]) >= min(lows_4h[:3])

    cierres_1h = [float(x[4]) for x in k1h]
    vols_1h = [float(x[7]) for x in k1h]
    taker_1h = [float(x[10]) for x in k1h[-6:]]
    vol_base_1h = sum(vols_1h[:-3]) / max(len(vols_1h[:-3]), 1)
    vol_rec_1h = sum(vols_1h[-3:]) / 3.0
    vol_ratio_1h = round(vol_rec_1h / max(vol_base_1h, 1e-9), 2)
    total_q_6h = sum(vols_1h[-6:])
    taker_buy_pct = round((sum(taker_1h) / max(total_q_6h, 1e-9)) * 100.0, 1)
    rsi_1h = calcular_rsi(cierres_1h, 14)

    cierres_15m = [float(x[4]) for x in k15m]
    highs_15m = [float(x[2]) for x in k15m[:-4]]
    vols_15m = [float(x[7]) for x in k15m]
    vol_15m_ratio = round((sum(vols_15m[-3:]) / 3.0) / max(sum(vols_15m[:-3]) / max(len(vols_15m[:-3]), 1), 1e-9), 2)
    max_prev_15m = max(highs_15m) if highs_15m else precio_actual
    if cierres_15m[-1] > max_prev_15m * 0.998 and vol_15m_ratio >= 1.25:
        gatillo_15m = "RUPTURA_TEMPRANA"
    elif cierres_15m[-1] >= cierres_15m[-8] and taker_buy_pct >= 53.0:
        gatillo_15m = "ACUMULACION_ACTIVA"
    else:
        gatillo_15m = "DEBILIDAD_15M"

    ob_ratio = 1.0
    if depth and "bids" in depth and "asks" in depth:
        bids_vol = sum(float(b[0]) * float(b[1]) for b in depth["bids"][:15])
        asks_vol = sum(float(a[0]) * float(a[1]) for a in depth["asks"][:15])
        ob_ratio = round(bids_vol / max(asks_vol, 1e-9), 2)

    return {
        "fib_30d": fib_30d,
        "estructura_1d": estructura_1d,
        "compresion_4h": compresion_4h,
        "minimos_crecientes_4h": minimos_crecientes_4h,
        "rsi_1h": rsi_1h,
        "vol_ratio_1h": vol_ratio_1h,
        "taker_buy_pct": taker_buy_pct,
        "gatillo_15m": gatillo_15m,
        "vol_15m_ratio": vol_15m_ratio,
        "ob_ratio": ob_ratio,
    }


def evaluar_probabilidad_y_etapa(cand: dict, mtf: dict, stats_moneda: dict):
    score = 52.0
    razones = []

    if mtf["estructura_1d"] in ("Compresión Base 1d", "Suelo / Base 1d"):
        score += 7.5
    elif mtf["estructura_1d"] == "Tramo Alto 1d":
        score += 5.0

    if mtf["compresion_4h"] <= 0.90:
        score += 5.5
    if mtf["minimos_crecientes_4h"]:
        score += 6.5
        razones.append("Mínimos crecientes 4H")

    if 42.0 <= mtf["rsi_1h"] <= 64.0:
        score += 4.5
    if mtf["vol_ratio_1h"] >= 1.25:
        score += 5.0
    if mtf["taker_buy_pct"] >= 56.0:
        score += 6.0
        razones.append(f"Taker Buy {mtf['taker_buy_pct']:.0f}%")

    if mtf["gatillo_15m"] == "RUPTURA_TEMPRANA":
        score += 7.5
        razones.append(f"15m:RUPTURA_TEMPRANA({mtf['vol_15m_ratio']}x)")
    elif mtf["gatillo_15m"] == "ACUMULACION_ACTIVA":
        score += 4.0

    if mtf["ob_ratio"] >= 1.50:
        score += 5.5
        razones.append(f"OB:{mtf['ob_ratio']}x")

    rep = stats_moneda.get("rep", 1)
    wins = stats_moneda.get("wins", 0)
    if rep >= 5:
        score += 4.5
        razones.append(f"Rep {rep}")
    elif rep >= 3:
        score += 2.5
    if wins >= 2:
        score += 4.0
        razones.append(f"Historial ganador ({wins} wins)")

    prob_ia = round(min(max(score, 40.0), 96.5), 1)

    if prob_ia >= 70.0 or (mtf["gatillo_15m"] == "RUPTURA_TEMPRANA" and mtf["ob_ratio"] >= 1.4):
        catalogacion = "ROJA"
        etapa_blindaje = "3⭐⭐⭐ ROJO CERTIFICADO"
    elif prob_ia >= 58.0 or mtf["gatillo_15m"] == "ACUMULACION_ACTIVA":
        catalogacion = "AMARILLA"
        etapa_blindaje = "2⭐⭐ AMARILLO"
    else:
        catalogacion = "VERDE"
        etapa_blindaje = "1⭐ VERDE"

    if prob_ia >= 85.0 and mtf["gatillo_15m"] == "RUPTURA_TEMPRANA":
        ventana = "⚡ Inminente (0-2d • ~1.0d)"
        ventana_corta = "0-2 días"
    elif prob_ia >= 68.0:
        ventana = "🔥 Corto Plazo (2-4d • ~2.5d)"
        ventana_corta = "2-4 días"
    else:
        ventana = "🌱 Maduración (6-8d • ~6.5d)"
        ventana_corta = "6-8 días"

    graduada = (catalogacion == "ROJA" and prob_ia >= UMBRAL_PROB_GRADUACION)
    motivo_txt = " + ".join(razones[:3]) if razones else f"Estructura/Absorción 4H ({mtf['compresion_4h']}x)"

    return {
        "prob_ia": prob_ia,
        "catalogacion": catalogacion,
        "etapa_blindaje": etapa_blindaje,
        "ventana": ventana,
        "ventana_corta": ventana_corta,
        "graduada": graduada,
        "motivo": motivo_txt,
    }


# ==============================================================================
# AUDITORÍA RETROACTIVA Y GESTIÓN DE MEMORIA 30 DÍAS
# ==============================================================================
def cargar_registros_maestros():
    registros = []
    for ruta in (ARCHIVO_EXCEL_PRINCIPAL, ARCHIVO_EXCEL_BACKUP, ARCHIVO_EXCEL_MAESTRO_UNIFICADO):
        if os.path.exists(ruta):
            try:
                wb = openpyxl.load_workbook(ruta, data_only=True)
                if "3_REGISTRO_MAESTRO" in wb.sheetnames:
                    ws = wb["3_REGISTRO_MAESTRO"]
                    for r in range(5, ws.max_row + 1):
                        moneda = ws.cell(r, 6).value
                        fecha = ws.cell(r, 2).value
                        if not moneda or not fecha:
                            continue
                        precio_ini = _a_float(ws.cell(r, 9).value, default=0.0)
                        if not es_moneda_valida(str(moneda), precio_ini):
                            continue
                        registros.append({
                            "fecha": str(fecha)[:10],
                            "periodo": str(ws.cell(r, 3).value or str(fecha)[:7]),
                            "nombre_mes": str(ws.cell(r, 4).value or ""),
                            "hora": str(ws.cell(r, 5).value or "00:00"),
                            "moneda": str(moneda).upper().strip(),
                            "catalogacion": str(ws.cell(r, 7).value or "VERDE").upper().strip(),
                            "etapa_blindaje": str(ws.cell(r, 8).value or "1⭐ VERDE"),
                            "precio_ini": precio_ini,
                            "var_24h": _a_float(ws.cell(r, 10).value, default=0.0),
                            "vol_1h": ws.cell(r, 11).value,
                            "taker_buy": ws.cell(r, 12).value,
                            "btc_ctx": str(ws.cell(r, 13).value or "LATERAL"),
                            "precio_max": _a_float(ws.cell(r, 14).value, default=precio_ini),
                            "max_subida": _a_float(ws.cell(r, 15).value, default=0.0),
                            "max_dd": _a_float(ws.cell(r, 16).value, default=0.0),
                            "tiempo_pico_h": _a_float(ws.cell(r, 17).value, default=0.0),
                            "orden_mov": str(ws.cell(r, 18).value or "LATERAL"),
                            "ret_24h": ws.cell(r, 19).value,
                            "ret_48h": ws.cell(r, 20).value,
                            "estructura_1d": str(ws.cell(r, 21).value or "1d"),
                            "fib": ws.cell(r, 22).value,
                            "rsi_1h": _a_float(ws.cell(r, 23).value, default=50.0),
                            "resultado": str(ws.cell(r, 24).value or "EN_SEGUIMIENTO_30D"),
                            "paso_pre_exp": str(ws.cell(r, 25).value or "NO"),
                            "operada": str(ws.cell(r, 26).value or "NO"),
                            "origen": str(ws.cell(r, 27).value or "Bot V7.2"),
                            "filtro_caida": str(ws.cell(r, 28).value or "OK"),
                            "filtro_falso_verde": str(ws.cell(r, 29).value or "NO_FALSO_VERDE"),
                            "recurrencia": int(_a_float(ws.cell(r, 30).value, default=1)),
                            "rec_ley1": str(ws.cell(r, 31).value or "NO (<3)"),
                            "escalada": str(ws.cell(r, 32).value or "NO (SOLO VERDE)"),
                            "clasif_verde": str(ws.cell(r, 33).value or "POTENCIAL_SUBIDA (MEDIO)"),
                            "entrega_pre_exp": str(ws.cell(r, 34).value or "RETENER_EN_CAZADOR"),
                            "confluencia": str(ws.cell(r, 35).value or "NO"),
                            "motivo_6_leyes": str(ws.cell(r, 36).value or ""),
                            "ventana_subida": str(ws.cell(r, 37).value or "2-4 días"),
                        })
                    if registros:
                        break
            except Exception:
                continue
    return registros


def deduplicar_registros(registros):
    unicos = {}
    for reg in registros:
        clave = (reg["fecha"], reg["hora"][:5], reg["moneda"], reg["catalogacion"])
        if clave not in unicos:
            unicos[clave] = reg
        else:
            if _a_float(reg["max_subida"]) > _a_float(unicos[clave]["max_subida"]):
                unicos[clave] = reg
    lista = list(unicos.values())
    lista.sort(key=lambda x: (x["fecha"], x["hora"], x["moneda"]))
    return lista


def enriquecer_6_leyes_y_auditar(registros, precios_vivos: dict, hoy_dt: datetime):
    por_moneda = defaultdict(list)
    for r in registros:
        por_moneda[r["moneda"]].append(r)

    for moneda, items in por_moneda.items():
        rep = len(items)
        colores = {x["catalogacion"] for x in items}
        tiene_verde = "VERDE" in colores
        tiene_amarilla = "AMARILLA" in colores
        tiene_roja = "ROJA" in colores

        if tiene_verde and tiene_amarilla and tiene_roja:
            escalada_txt = "SI (🟢->🟡->🔴)"
        elif tiene_roja and (tiene_verde or tiene_amarilla):
            escalada_txt = "PARCIAL (🟢→🔴)" if tiene_verde else "PARCIAL (🟡→🔴)"
        elif tiene_verde and tiene_amarilla:
            escalada_txt = "PARCIAL (🟢->🟡)"
        elif tiene_roja:
            escalada_txt = "PARCIAL (🔴)"
        else:
            escalada_txt = "NO (SOLO VERDE)"

        for x in items:
            x["recurrencia"] = rep
            x["rec_ley1"] = "SI (>=3)" if rep >= 3 else "NO (<3)"
            x["escalada"] = escalada_txt

            try:
                f_dt = datetime.strptime(x["fecha"], "%Y-%m-%d").replace(tzinfo=TZ_ART)
                dias_trans = max((hoy_dt - f_dt).days, 0)
            except Exception:
                dias_trans = 30

            p_vivo = precios_vivos.get(moneda)
            p_ini = _a_float(x.get("precio_ini"), default=0.0)
            if p_vivo and dias_trans <= DIAS_SEGUIMIENTO_OBLIGATORIO and p_ini > 0:
                if p_vivo > _a_float(x.get("precio_max"), default=p_ini):
                    x["precio_max"] = p_vivo
                    x["max_subida"] = round((p_vivo - p_ini) / p_ini, 6)
                dd_actual = round((p_vivo - p_ini) / p_ini, 6)
                if dd_actual < _a_float(x.get("max_dd"), default=0.0):
                    x["max_dd"] = dd_actual

            max_sub = _a_float(x.get("max_subida"), default=0.0)
            max_dd = _a_float(x.get("max_dd"), default=0.0)
            falso_verde = str(x.get("filtro_falso_verde") or "NO_FALSO_VERDE")

            if max_sub >= OBJETIVO_GANADORA_PCT:
                x["resultado"] = "GANADORA_OBJETIVO (>=+10%)"
                x["paso_pre_exp"] = "SÍ (Ganadoras)"
            elif max_sub >= 0.08:
                x["resultado"] = "REBOTE_EXITOSO (>=+8%)"
                x["paso_pre_exp"] = "SÍ (Ganadoras)"
            elif dias_trans <= DIAS_SEGUIMIENTO_OBLIGATORIO and str(x.get("resultado", "")).startswith("EN_"):
                x["resultado"] = f"EN_SEGUIMIENTO_30D (Día {dias_trans}/30)"
            elif max_sub >= 0.04:
                x["resultado"] = "AVANCE_MODERADO (+4% a +8%)"
            elif max_dd <= -0.07:
                x["resultado"] = "INVALIDADA (<-7%)"

            if max_dd <= -0.08 or falso_verde.startswith("FALSO_VERDE"):
                x["filtro_caida"] = "CAIDA_LIBRE" if max_dd <= -0.08 else "OK"
                if not falso_verde.startswith("FALSO_VERDE"):
                    x["filtro_falso_verde"] = "FALSO_VERDE_CAIDA"
                x["clasif_verde"] = "FALSO_VERDE / DESCARTAR"
                x["entrega_pre_exp"] = "DESCARTADA_MALEZA"
                x["motivo_6_leyes"] = f"Bloqueada: {x['filtro_falso_verde']}"
            elif rep >= 3 and tiene_roja:
                x["clasif_verde"] = "POTENCIAL_SUBIDA (ALTA >=90%)"
                x["entrega_pre_exp"] = "APROBADA_A_PRE_EXPLOSION"
                x["confluencia"] = "SÍ (65.5%)"
                x["motivo_6_leyes"] = "Cumple 6 Leyes + Limpieza Rojo (>=90%) -> Pasa a Pre-Explosión Verde"
            else:
                x["clasif_verde"] = "POTENCIAL_SUBIDA (MEDIO)"
                x["entrega_pre_exp"] = "RETENER_EN_CAZADOR"
                x["motivo_6_leyes"] = "En seguimiento 30d; aguarda confirmación Rojo >=90%"

    return registros


# ==============================================================================
# EVALUADOR DE FÓRMULAS EXCEL & INYECCIÓN DE CACHÉ XML (BLINDADO ANTI-RECURSIÓN)
# ==============================================================================
MAX_EVAL_DEPTH = 45


def _cumple_criterio_excel(val, crit) -> bool:
    if crit is None:
        return val is None
    if isinstance(crit, (int, float)):
        return isinstance(val, (int, float)) and abs(float(val) - float(crit)) < 1e-9

    s = str(crit).strip()
    m = re.match(r"^(>=|<=|<>|>|<|=)\s*(-?\d+(?:\.\d+)?)$", s)
    if m:
        op, num_str = m.group(1), m.group(2)
        if not isinstance(val, (int, float)):
            return False
        v = float(val)
        n = float(num_str)
        if op == ">=":
            return v >= n - 1e-12
        if op == "<=":
            return v <= n + 1e-12
        if op == ">":
            return v > n + 1e-12
        if op == "<":
            return v < n - 1e-12
        if op == "<>":
            return abs(v - n) >= 1e-12
        if op == "=":
            return abs(v - n) < 1e-12

    if s.startswith("<>"):
        target = s[2:]
        return str(val or "") != target
    if s.endswith("*"):
        prefix = s[:-1]
        return str(val or "").startswith(prefix)
    return str(val or "") == s


def _col_to_idx(col_str: str) -> int:
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx


def _parse_cell_ref(ref: str):
    m = re.match(r"^\$?([A-Z]+)\$?(\d+)$", (ref or "").strip())
    if not m:
        return None, None
    return _col_to_idx(m.group(1)), int(m.group(2))


def _resolve_sheet_and_range(wb, default_ws, range_expr: str):
    expr = (range_expr or "").strip()
    if "!" in expr:
        sh_part, rng_part = expr.split("!", 1)
        sh_name = sh_part.strip("'")
        ws = wb[sh_name] if sh_name in wb.sheetnames else default_ws
    else:
        ws = default_ws
        rng_part = expr

    if ":" in rng_part:
        c1, c2 = rng_part.split(":", 1)
        col1, row1 = _parse_cell_ref(c1)
        col2, row2 = _parse_cell_ref(c2)
    else:
        col1, row1 = _parse_cell_ref(rng_part)
        col2, row2 = col1, row1

    return ws, col1, row1, col2, row2


def _resolve_range(wb, default_ws, range_expr: str, cache: dict = None, _depth: int = 0, _visiting=None):
    ws, col1, row1, col2, row2 = _resolve_sheet_and_range(wb, default_ws, range_expr)
    if not col1 or not row1:
        return []
    row2 = min(row2 or row1, ws.max_row)
    col2 = min(col2 or col1, ws.max_column)
    vals = []
    for r in range(row1, row2 + 1):
        for c in range(col1, col2 + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.startswith("=") and cache is not None and _depth < MAX_EVAL_DEPTH:
                key = (ws.title, r, c)
                if key in cache:
                    v = cache[key]
                elif _visiting is None or key not in _visiting:
                    vis = set(_visiting) if _visiting else set()
                    vis.add(key)
                    v = _eval_formula(wb, ws, cache, v, _depth + 1, vis)
                    cache[key] = v
            vals.append(v)
    return vals


def _split_args(arg_str: str):
    args, cur, in_q, depth = [], [], False, 0
    for ch in (arg_str or ""):
        if ch == '"':
            in_q = not in_q
            cur.append(ch)
        elif not in_q:
            if ch == "(":
                depth += 1
                cur.append(ch)
            elif ch == ")":
                depth -= 1
                cur.append(ch)
            elif ch == "," and depth == 0:
                args.append("".join(cur).strip())
                cur = []
            else:
                cur.append(ch)
        else:
            cur.append(ch)
    if cur:
        args.append("".join(cur).strip())
    return args


def _encontrar_div_top_level(expr: str) -> int:
    in_q, depth = False, 0
    for i, ch in enumerate(expr or ""):
        if ch == '"':
            in_q = not in_q
        elif not in_q:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "/" and depth == 0:
                return i
    return -1


def _eval_cond(wb, ws, cache: dict, cond_expr: str, _depth: int = 0, _visiting=None) -> bool:
    if _depth > MAX_EVAL_DEPTH:
        return False
    c = (cond_expr or "").strip()
    if not c:
        return False

    m = re.match(r"^(.+?)\s*(>=|<=|<>|=|>|<)\s*(.+)$", c)
    if m:
        left_raw, op, right_raw = m.group(1).strip(), m.group(2), m.group(3).strip()
        lv = _eval_token(wb, ws, cache, left_raw, _depth + 1, _visiting)
        rv = _eval_token(wb, ws, cache, right_raw, _depth + 1, _visiting)
        if isinstance(lv, (int, float)) and isinstance(rv, (int, float)):
            a, b = float(lv), float(rv)
            if op == ">=":
                return a >= b - 1e-12
            if op == "<=":
                return a <= b + 1e-12
            if op == ">":
                return a > b + 1e-12
            if op == "<":
                return a < b + 1e-12
            if op == "<>":
                return abs(a - b) >= 1e-12
            if op == "=":
                return abs(a - b) < 1e-12
        sa, sb = str(lv if lv is not None else ""), str(rv if rv is not None else "")
        if op == "=":
            return sa == sb
        if op == "<>":
            return sa != sb
        return False

    val = _eval_token(wb, ws, cache, c, _depth + 1, _visiting)
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val != 0
    return bool(val)


def _eval_countifs(wb, ws, cache: dict, raw_args: str, _depth: int = 0, _visiting=None) -> int:
    args = _split_args(raw_args)
    if len(args) < 2 or len(args) % 2 != 0:
        return 0
    rangos_vals = []
    criterios = []
    for i in range(0, len(args), 2):
        vals = _resolve_range(wb, ws, args[i], cache, _depth + 1, _visiting)
        crit_raw = args[i + 1].strip()
        if len(crit_raw) >= 2 and crit_raw.startswith('"') and crit_raw.endswith('"'):
            crit = crit_raw[1:-1]
        else:
            crit = _eval_token(wb, ws, cache, crit_raw, _depth + 1, _visiting)
        rangos_vals.append(vals)
        criterios.append(crit)

    if not rangos_vals or not rangos_vals[0]:
        return 0
    n = min(len(r) for r in rangos_vals)
    total = 0
    for idx in range(n):
        if all(_cumple_criterio_excel(rangos_vals[p][idx], criterios[p]) for p in range(len(rangos_vals))):
            total += 1
    return total


def _eval_sumifs(wb, ws, cache: dict, raw_args: str, _depth: int = 0, _visiting=None) -> float:
    args = _split_args(raw_args)
    if len(args) < 3 or (len(args) - 1) % 2 != 0:
        return 0.0
    sum_vals = _resolve_range(wb, ws, args[0], cache, _depth + 1, _visiting)
    rangos_vals = []
    criterios = []
    for i in range(1, len(args), 2):
        vals = _resolve_range(wb, ws, args[i], cache, _depth + 1, _visiting)
        crit_raw = args[i + 1].strip()
        if len(crit_raw) >= 2 and crit_raw.startswith('"') and crit_raw.endswith('"'):
            crit = crit_raw[1:-1]
        else:
            crit = _eval_token(wb, ws, cache, crit_raw, _depth + 1, _visiting)
        rangos_vals.append(vals)
        criterios.append(crit)

    if not sum_vals or not rangos_vals:
        return 0.0
    n = min([len(sum_vals)] + [len(r) for r in rangos_vals])
    acc = 0.0
    for idx in range(n):
        if all(_cumple_criterio_excel(rangos_vals[p][idx], criterios[p]) for p in range(len(rangos_vals))):
            v = sum_vals[idx]
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                acc += float(v)
    return round(acc, 6)


def _eval_token(wb, ws, cache: dict, tok: str, _depth: int = 0, _visiting=None):
    if _visiting is None:
        _visiting = set()
    if _depth > MAX_EVAL_DEPTH:
        return 0

    t = (tok or "").strip()
    if not t:
        return 0

    if len(t) >= 2 and t.startswith('"') and t.endswith('"'):
        return t[1:-1]

    if re.match(r"^-?\d+(?:\.\d+)?$", t):
        return float(t) if "." in t else int(t)

    if re.match(r"^[A-Za-z0-9_]+\(.*\)$", t):
        return _eval_formula(wb, ws, cache, "=" + t, _depth + 1, _visiting)

    col, row = _parse_cell_ref(t)
    if col and row:
        key = (ws.title, row, col)
        if key in cache:
            return cache[key]
        if key in _visiting:
            return 0
        raw = ws.cell(row, col).value
        if isinstance(raw, str) and raw.startswith("="):
            next_vis = set(_visiting)
            next_vis.add(key)
            val = _eval_formula(wb, ws, cache, raw, _depth + 1, next_vis)
            cache[key] = val
            return val
        return raw

    return t


def _eval_formula(wb, ws, cache: dict, formula: str, _depth: int = 0, _visiting=None):
    if _visiting is None:
        _visiting = set()
    if _depth > MAX_EVAL_DEPTH:
        return 0

    f = (formula or "").strip()
    if not f.startswith("="):
        return f

    body = f[1:].strip()
    if not body:
        return 0

    if len(body) >= 2 and body.startswith('"') and body.endswith('"'):
        return body[1:-1]

    if re.match(r"^-?\d+(?:\.\d+)?$", body):
        return float(body) if "." in body else int(body)

    div_pos = _encontrar_div_top_level(body)
    if div_pos != -1:
        num_expr = body[:div_pos].strip()
        den_expr = body[div_pos + 1:].strip()
        num = _eval_formula(wb, ws, cache, "=" + num_expr, _depth + 1, _visiting)
        den = _eval_formula(wb, ws, cache, "=" + den_expr, _depth + 1, _visiting)
        if isinstance(num, (int, float)) and isinstance(den, (int, float)) and den != 0:
            return round(float(num) / float(den), 6)
        return 0

    upper_body = body.upper()

    if upper_body.startswith("IFERROR(") and body.endswith(")"):
        args = _split_args(body[8:-1])
        if len(args) >= 2:
            val = _eval_formula(wb, ws, cache, "=" + args[0], _depth + 1, _visiting)
            if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
                return _eval_token(wb, ws, cache, args[1], _depth + 1, _visiting)
            return val
        return 0

    if upper_body.startswith("IF(") and body.endswith(")"):
        args = _split_args(body[3:-1])
        if len(args) >= 2:
            cond = args[0]
            cond_upper = cond.strip().upper()
            if cond_upper.startswith("OR(") and cond.strip().endswith(")"):
                sub = _split_args(cond.strip()[3:-1])
                cond_ok = any(_eval_cond(wb, ws, cache, s, _depth + 1, _visiting) for s in sub)
            elif cond_upper.startswith("AND(") and cond.strip().endswith(")"):
                sub = _split_args(cond.strip()[4:-1])
                cond_ok = all(_eval_cond(wb, ws, cache, s, _depth + 1, _visiting) for s in sub)
            else:
                cond_ok = _eval_cond(wb, ws, cache, cond, _depth + 1, _visiting)

            if cond_ok:
                chosen = args[1]
            else:
                chosen = args[2] if len(args) >= 3 else "0"

            chosen_s = chosen.strip()
            if len(chosen_s) >= 2 and chosen_s.startswith('"') and chosen_s.endswith('"'):
                return chosen_s[1:-1]
            return _eval_token(wb, ws, cache, chosen_s, _depth + 1, _visiting)
        return 0

    if upper_body.startswith("COUNTIFS(") and body.endswith(")"):
        return _eval_countifs(wb, ws, cache, body[9:-1], _depth + 1, _visiting)

    if upper_body.startswith("SUMIFS(") and body.endswith(")"):
        return _eval_sumifs(wb, ws, cache, body[7:-1], _depth + 1, _visiting)

    if upper_body.startswith("SUM(") and body.endswith(")"):
        vals = _resolve_range(wb, ws, body[4:-1], cache, _depth + 1, _visiting)
        total = sum(float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool))
        return round(total, 6)

    if upper_body.startswith("AVERAGE(") and body.endswith(")"):
        vals = _resolve_range(wb, ws, body[8:-1], cache, _depth + 1, _visiting)
        nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        return round(sum(nums) / len(nums), 6) if nums else 0

    col, row = _parse_cell_ref(body)
    if col and row:
        return _eval_token(wb, ws, cache, body, _depth + 1, _visiting)

    return 0


def inyectar_cache_formulas_xlsx(ruta_xlsx: str):
    if not os.path.exists(ruta_xlsx):
        return
    try:
        wb = openpyxl.load_workbook(ruta_xlsx, data_only=False)
    except Exception:
        return

    cache = {}
    evaluados_por_hoja = defaultdict(dict)

    for sh_name in wb.sheetnames:
        ws = wb[sh_name]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str) and val.startswith("="):
                    res = _eval_formula(wb, ws, cache, val, 0, {(sh_name, r, c)})
                    cache[(sh_name, r, c)] = res
                    coord = f"{get_column_letter(c)}{r}"
                    evaluados_por_hoja[sh_name][coord] = res

    if not evaluados_por_hoja:
        return

    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns_main)

    tmp_dir = tempfile.mkdtemp(prefix="xlsx_cache_")
    try:
        with zipfile.ZipFile(ruta_xlsx, "r") as zin:
            zin.extractall(tmp_dir)

        wb_xml_path = os.path.join(tmp_dir, "xl", "workbook.xml")
        rels_xml_path = os.path.join(tmp_dir, "xl", "_rels", "workbook.xml.rels")
        if not (os.path.exists(wb_xml_path) and os.path.exists(rels_xml_path)):
            return

        rid_to_target = {}
        rels_tree = ET.parse(rels_xml_path)
        for rel in rels_tree.getroot():
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target", "")
            if rid and target:
                target_clean = target.lstrip("/")
                if not target_clean.startswith("xl/"):
                    target_clean = "xl/" + target_clean
                rid_to_target[rid] = os.path.normpath(os.path.join(tmp_dir, target_clean))

        wb_tree = ET.parse(wb_xml_path)
        ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        sheet_to_path = {}
        for sh_el in wb_tree.getroot().findall(f".//{{{ns_main}}}sheet"):
            name = sh_el.attrib.get("name")
            rid = sh_el.attrib.get(f"{{{ns_r}}}id")
            if name and rid in rid_to_target:
                sheet_to_path[name] = rid_to_target[rid]

        for sh_name, celdas_map in evaluados_por_hoja.items():
            xml_path = sheet_to_path.get(sh_name)
            if not xml_path or not os.path.exists(xml_path):
                continue
            stree = ET.parse(xml_path)
            sroot = stree.getroot()
            for c_el in sroot.findall(f".//{{{ns_main}}}c"):
                ref = c_el.attrib.get("r")
                if ref not in celdas_map:
                    continue
                val_calc = celdas_map[ref]
                v_el = c_el.find(f"{{{ns_main}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns_main}}}v")
                if isinstance(val_calc, (int, float)) and not isinstance(val_calc, bool):
                    if "t" in c_el.attrib:
                        del c_el.attrib["t"]
                    v_el.text = str(val_calc)
                else:
                    c_el.attrib["t"] = "str"
                    v_el.text = str(val_calc if val_calc is not None else "")
            stree.write(xml_path, encoding="utf-8", xml_declaration=True)

        tmp_zip = ruta_xlsx + ".tmp"
        with zipfile.ZipFile(tmp_zip, "w", zipfile.ZIP_DEFLATED) as zout:
            for root_dir, _, files in os.walk(tmp_dir):
                for fname in files:
                    full_p = os.path.join(root_dir, fname)
                    rel_p = os.path.relpath(full_p, tmp_dir)
                    zout.write(full_p, rel_p)
        shutil.move(tmp_zip, ruta_xlsx)
    except Exception:
        pass
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


# ==============================================================================
# GENERACIÓN DE EXCEL PRINCIPAL, BACKUP, MAESTRO UNIFICADO Y GRÁFICOS
# ==============================================================================
def estilizar_hoja_base(ws, titulo: str, subtitulo: str, headers: list, freeze_cell="A5"):
    ws.views.sheetView[0].showGridLines = True
    fill_navy = PatternFill("solid", fgColor="1B2A4A")
    fill_sub = PatternFill("solid", fgColor="2C3E50")
    fill_hdr = PatternFill("solid", fgColor="243B53")
    font_title = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9, italic=True, color="E2E8F0")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)

    max_c = max(len(headers), 1)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_c)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_c)

    c1 = ws.cell(1, 1, titulo)
    c1.font = font_title
    c1.fill = fill_navy
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    c2 = ws.cell(2, 1, subtitulo)
    c2.font = font_sub
    c2.fill = fill_sub
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 8

    ws.row_dimensions[4].height = 24
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(4, idx, h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.border = borde
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.freeze_panes = freeze_cell
    if max_c >= 1:
        ws.auto_filter.ref = f"A4:{get_column_letter(max_c)}4"


def construir_workbook_cazador(ruta_xlsx: str, registros: list, activas_list: list, graduadas_list: list, btc_ctx: str, ahora_str: str):
    wb = openpyxl.Workbook()
    ws_res = wb.active
    ws_res.title = "1_RESUMEN_EJECUTIVO"
    ws_cal = wb.create_sheet("2_CALIBRACION_6_LEYES")
    ws_reg = wb.create_sheet("3_REGISTRO_MAESTRO")
    ws_act = wb.create_sheet("4_RADAR_ACTIVO_30D")
    ws_grad = wb.create_sheet("5_GRADUADAS_PRE_EXP")

    # 3_REGISTRO_MAESTRO
    headers_reg = [
        "ID", "Fecha", "Periodo", "Mes", "Hora", "Moneda", "Catalogación",
        "Etapa Blindaje", "Precio Ini", "Var 24h %", "Vol 1H", "Taker Buy %",
        "BTC Ctx", "Precio Máx", "Máx Subida", "Máx DD", "Tiempo Pico (h)",
        "Orden Mov", "Ret 24h", "Ret 48h", "Estructura 1D", "Fib 30D",
        "RSI 1H", "Resultado", "Paso Pre-Exp", "Operada", "Origen",
        "Filtro Caída", "Filtro Falso Verde", "Recurrencia", "Rec Ley 1",
        "Escalada", "Clasif Verde", "Entrega Pre-Exp", "Confluencia",
        "Motivo 6 Leyes", "Ventana Subida"
    ]
    estilizar_hoja_base(
        ws_reg,
        "CAZADOR TÁCTICO V7.2.4 • REGISTRO MAESTRO DE SEÑALES Y AUDITORÍA 30D",
        f"Actualizado: {ahora_str} ART | Contexto BTC: {btc_ctx} | Registros: {len(registros)}",
        headers_reg,
        "G5"
    )

    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_roja = PatternFill("solid", fgColor="FEE2E2")
    fill_amar = PatternFill("solid", fgColor="FEF3C7")
    fill_verd = PatternFill("solid", fgColor="DCFCE7")
    thin = Side(border_style="thin", color="E2E8F0")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)

    for idx, r in enumerate(registros, start=1):
        fila = 4 + idx
        cat = str(r.get("catalogacion") or "VERDE").upper()
        row_vals = [
            idx, r.get("fecha"), r.get("periodo"), r.get("nombre_mes"), r.get("hora"),
            r.get("moneda"), cat, r.get("etapa_blindaje"), _a_float(r.get("precio_ini")),
            _a_float(r.get("var_24h")), r.get("vol_1h"), r.get("taker_buy"),
            r.get("btc_ctx"), _a_float(r.get("precio_max")), _a_float(r.get("max_subida")),
            _a_float(r.get("max_dd")), _a_float(r.get("tiempo_pico_h")), r.get("orden_mov"),
            r.get("ret_24h"), r.get("ret_48h"), r.get("estructura_1d"), r.get("fib"),
            _a_float(r.get("rsi_1h"), 50.0), r.get("resultado"), r.get("paso_pre_exp"),
            r.get("operada"), r.get("origen"), r.get("filtro_caida"), r.get("filtro_falso_verde"),
            int(_a_float(r.get("recurrencia"), 1)), r.get("rec_ley1"), r.get("escalada"),
            r.get("clasif_verde"), r.get("entrega_pre_exp"), r.get("confluencia"),
            r.get("motivo_6_leyes"), r.get("ventana_subida")
        ]
        for c_i, val in enumerate(row_vals, start=1):
            cell = ws_reg.cell(fila, c_i, val)
            cell.border = borde
            cell.font = Font(name="Calibri", size=9, color="0F172A")
            if c_i == 7:
                if cat == "ROJA":
                    cell.fill = fill_roja
                elif cat == "AMARILLA":
                    cell.fill = fill_amar
                else:
                    cell.fill = fill_verd
                cell.alignment = Alignment(horizontal="center")
            elif idx % 2 == 0:
                cell.fill = fill_zebra
            if c_i in (9, 14):
                cell.number_format = "0.000000"
            elif c_i in (15, 16):
                cell.number_format = "0.00%"

    # 2_CALIBRACION_6_LEYES
    headers_cal = [
        "Etapa / Estructura", "Señales Históricas", "Rebotes >= +8% (REAL)",
        "Tasa Acierto", "Subida Promedio", "DD Promedio", "Stop Calibrado",
        "% Rebotes s/ Señales (Fórmula)"
    ]
    estilizar_hoja_base(
        ws_cal,
        "CALIBRACIÓN OFICIAL ETAPA 1 • ESTADÍSTICAS Y REBOTES >= +8% (REAL)",
        f"Umbral Graduación: {UMBRAL_PROB_GRADUACION:.0f}% | Stop: {STOP_OPTIMO_CALIBRADO:.1%} | Objetivo: +{OBJETIVO_GANADORA_PCT:.0%}",
        headers_cal,
        "A5"
    )
    for idx, row_c in enumerate(CALIBRACION_OFICIAL, start=1):
        fila = 4 + idx
        etapa_lbl, n_sig, n_reb, tasa, sub_p, dd_p, stp = row_c
        ws_cal.cell(fila, 1, etapa_lbl)
        ws_cal.cell(fila, 2, n_sig)
        ws_cal.cell(fila, 3, n_reb)
        ws_cal.cell(fila, 4, tasa).number_format = "0.00%"
        ws_cal.cell(fila, 5, sub_p).number_format = "0.00%"
        ws_cal.cell(fila, 6, dd_p).number_format = "0.00%"
        ws_cal.cell(fila, 7, stp).number_format = "0.00%"
        c_form = ws_cal.cell(fila, 8, f"=IF(B{fila}=0,0,C{fila}/B{fila})")
        c_form.number_format = "0.00%"
        for c_i in range(1, 9):
            ws_cal.cell(fila, c_i).border = borde
            ws_cal.cell(fila, c_i).font = Font(name="Calibri", size=10, color="0F172A")

    # 1_RESUMEN_EJECUTIVO
    headers_res = ["Métrica / Indicador", "Valor", "Detalle Operativo"]
    estilizar_hoja_base(
        ws_res,
        "RESUMEN EJECUTIVO • CAZADOR TÁCTICO ETAPA 1",
        f"Fecha ART: {ahora_str} | BTC Contexto: {btc_ctx}",
        headers_res,
        "A5"
    )
    res_rows = [
        ("Total Registros Históricos", len(registros), "3_REGISTRO_MAESTRO"),
        ("Perlas Activas (Radar 30d)", len(activas_list), "4_RADAR_ACTIVO_30D"),
        ("Perlas Graduadas (>=90% Roja)", len(graduadas_list), "5_GRADUADAS_PRE_EXP"),
        ("Total Señales Calibración", "=SUM('2_CALIBRACION_6_LEYES'!B5:B10)", "2_CALIBRACION_6_LEYES"),
        ("Total Rebotes >= +8% (REAL)", "=SUM('2_CALIBRACION_6_LEYES'!C5:C10)", "2_CALIBRACION_6_LEYES"),
    ]
    for idx, (m_lbl, m_val, m_det) in enumerate(res_rows, start=1):
        fila = 4 + idx
        ws_res.cell(fila, 1, m_lbl).font = Font(name="Calibri", size=10, bold=True)
        ws_res.cell(fila, 2, m_val).font = Font(name="Calibri", size=10, bold=True)
        ws_res.cell(fila, 3, m_det).font = Font(name="Calibri", size=10)
        for c_i in range(1, 4):
            ws_res.cell(fila, c_i).border = borde

    # 4_RADAR_ACTIVO_30D
    headers_act = [
        "Moneda", "Catalogación", "Prob IA %", "Días Radar", "Precio Inicio",
        "Precio Actual", "Precio Máx", "Avance %", "Acción Matriz", "Dictamen"
    ]
    estilizar_hoja_base(ws_act, "RADAR ACTIVO 30D • PERLAS EN SEGUIMIENTO", f"Actualizado: {ahora_str}", headers_act, "A5")
    for idx, item in enumerate(activas_list, start=1):
        fila = 4 + idx
        vals = [
            item.get("moneda"), item.get("catalogacion"), _a_float(item.get("prob_ia")),
            int(_a_float(item.get("dias_radar"))), _a_float(item.get("precio_inicio")),
            _a_float(item.get("precio_actual")), _a_float(item.get("precio_max")),
            _a_float(item.get("avance_seq")), item.get("accion_matriz"), item.get("dictamen")
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_act.cell(fila, c_i, v)
            c.border = borde
            c.font = Font(name="Calibri", size=9)
            if c_i == 8:
                c.number_format = "0.00%"

    # 5_GRADUADAS_PRE_EXP
    headers_grad = [
        "Moneda", "Etapa Blindaje", "Prob IA %", "Precio Actual", "Ventana", "Acción Matriz"
    ]
    estilizar_hoja_base(ws_grad, "GRADUADAS A PRE-EXPLOSIÓN VERDE (>=90%)", f"Actualizado: {ahora_str}", headers_grad, "A5")
    for idx, item in enumerate(graduadas_list, start=1):
        fila = 4 + idx
        vals = [
            item.get("moneda"), item.get("etapa_blindaje"), _a_float(item.get("prob_ia")),
            _a_float(item.get("precio_actual")), item.get("ventana"), item.get("accion_matriz")
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_grad.cell(fila, c_i, v)
            c.border = borde
            c.font = Font(name="Calibri", size=9)

    for ws in wb.worksheets:
        for col_idx in range(1, ws.max_column + 1):
            col_ltr = get_column_letter(col_idx)
            max_len = len(str(ws.cell(4, col_idx).value or ""))
            for r_i in range(5, min(ws.max_row + 1, 120)):
                txt = str(ws.cell(r_i, col_idx).value or "")
                if not txt.startswith("="):
                    max_len = max(max_len, len(txt))
            ws.column_dimensions[col_ltr].width = min(max(max_len + 4, 12), 44)

    wb.save(ruta_xlsx)
    inyectar_cache_formulas_xlsx(ruta_xlsx)


def generar_grafico_resumen(activas_list: list, graduadas_list: list, ruta_png="resumen_tactico.png"):
    try:
        top_items = sorted(graduadas_list + activas_list, key=lambda x: _a_float(x.get("prob_ia")), reverse=True)[:8]
        if not top_items:
            return None
        labels = [x.get("moneda", "") for x in top_items][::-1]
        probs = [_a_float(x.get("prob_ia")) for x in top_items][::-1]
        colors = ["#16a34a" if p >= 90 else ("#dc2626" if p >= 70 else "#d97706") for p in probs]

        fig, ax = plt.subplots(figsize=(7.5, 3.8), dpi=130)
        ax.barh(labels, probs, color=colors)
        ax.set_xlim(0, 105)
        ax.set_xlabel("Probabilidad IA (%)")
        ax.set_title("Cazador Táctico • Top Candidatas por Probabilidad IA")
        ax.grid(axis="x", linestyle="--", alpha=0.4)
        for i, v in enumerate(probs):
            ax.text(v + 1.0, i, f"{v:.1f}%", va="center", fontsize=8.5, fontweight="bold")
        plt.tight_layout()
        plt.savefig(ruta_png)
        plt.close(fig)
        return ruta_png
    except Exception:
        return None


# ==============================================================================
# ENVÍO A TELEGRAM (TEXTO + GRÁFICO + EXCEL EN HILO 4)
# ==============================================================================
def _resolver_thread_tactico() -> int:
    raw = (os.getenv("TOPIC_ID_TACTICO") or TOPIC_ID_TACTICO or str(TOPIC_TACTICO_OBJETIVO)).strip()
    return int(raw) if raw.isdigit() else TOPIC_TACTICO_OBJETIVO


def enviar_telegram(texto: str, ruta_imagen: str = None, ruta_excel: str = None, caption_excel: str = ""):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print(f"[TG WARN] Faltan credenciales (token={bool(TELEGRAM_BOT_TOKEN)}, chat_id={bool(TELEGRAM_CHAT_ID)})")
        return

    thread_id = _resolver_thread_tactico()
    base_params = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": thread_id,
    }
    print(f"[TG DEBUG] Cazador Táctico -> chat_id={TELEGRAM_CHAT_ID} | thread_id={thread_id}")

    try:
        if ruta_imagen and os.path.exists(ruta_imagen):
            with open(ruta_imagen, "rb") as img_f:
                payload = dict(base_params)
                payload["caption"] = texto[:1000]
                resp = requests.post(
                    f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto",
                    data=payload,
                    files={"photo": img_f},
                    timeout=20,
                )
                r = resp.json() if resp.content else {}
                print(f"[TG {'OK' if r.get('ok') else 'ERR'}] sendPhoto thread={thread_id}: {r.get('description', 'OK')}")
            if len(texto) > 1000:
                for i in range(1000, len(texto), 3800):
                    payload = dict(base_params)
                    payload["text"] = texto[i:i + 3800]
                    requests.post(
                        f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage",
                        data=payload,
                        timeout=15,
                    )
        else:
            for i in range(0, len(texto), 3800):
                payload = dict(base_params)
                payload["text"] = texto[i:i + 3800]
                resp = requests.post(
                    f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage",
                    data=payload,
                    timeout=15,
                )
                r = resp.json() if resp.content else {}
                print(f"[TG {'OK' if r.get('ok') else 'ERR'}] sendMessage thread={thread_id}: {r.get('description', 'OK')}")

        if ruta_excel and os.path.exists(ruta_excel):
            with open(ruta_excel, "rb") as doc_f:
                payload_doc = dict(base_params)
                payload_doc["caption"] = (caption_excel or f"📊 {os.path.basename(ruta_excel)}")[:1000]
                resp_doc = requests.post(
                    f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument",
                    data=payload_doc,
                    files={"document": doc_f},
                    timeout=40,
                )
                r_doc = resp_doc.json() if resp_doc.content else {}
                print(f"[TG {'OK' if r_doc.get('ok') else 'ERR'}] sendDocument ({os.path.basename(ruta_excel)}) thread={thread_id}: {r_doc.get('description', 'OK')}")
    except Exception as e:
        print(f"[TG EXC] enviar_telegram: {e}")


# ==============================================================================
# FLUJO PRINCIPAL ETAPA 1
# ==============================================================================
def main():
    ahora = ahora_art()
    fecha_hoy = ahora.strftime("%Y-%m-%d")
    periodo_hoy = ahora.strftime("%Y-%m")
    mes_hoy = MESES_ES.get(ahora.strftime("%m"), ahora.strftime("%B"))
    hora_hoy = ahora.strftime("%H:%M")
    ahora_str = ahora.strftime("%Y-%m-%d %H:%M")

    btc_ctx = obtener_contexto_btc()
    historial_perlas = cargar_y_blindar_historial_perlas(fecha_hoy)
    activas = historial_perlas["activas"]
    graduadas = historial_perlas["graduadas"]

    registros_prev = cargar_registros_maestros()
    stats_por_moneda = defaultdict(lambda: {"rep": 0, "wins": 0})
    for r in registros_prev:
        m = r["moneda"]
        stats_por_moneda[m]["rep"] += 1
        if _a_float(r.get("max_subida")) >= 0.08:
            stats_por_moneda[m]["wins"] += 1

    universo = escanear_universo_3_bandas()
    precios_vivos = {u["moneda"]: _a_float(u["precio"]) for u in universo if u.get("moneda")}

    for k, v in activas.items():
        if k not in precios_vivos and _a_float(v.get("precio_actual")) > 0:
            precios_vivos[k] = _a_float(v.get("precio_actual"))

    nuevos_registros = []
    for cand in universo:
        mon = cand["moneda"]
        sym = cand["symbol"]
        precio = _a_float(cand["precio"])
        mtf = analizar_multi_tf(sym, precio)
        if not mtf:
            continue

        st = stats_por_moneda[mon]
        eval_res = evaluar_probabilidad_y_etapa(cand, mtf, st)
        prob_ia = eval_res["prob_ia"]
        cat = eval_res["catalogacion"]
        etapa_blindaje = eval_res["etapa_blindaje"]
        graduada = eval_res["graduada"]

        prev_item = activas.get(mon) or graduadas.get(mon) or {}
        p_ini = _a_float(prev_item.get("precio_inicio"), default=precio)
        if p_ini <= 0:
            p_ini = precio
        p_max = max(_a_float(prev_item.get("precio_max"), default=precio), precio)
        dias_radar = int(_a_float(prev_item.get("dias_radar"), default=0)) + (1 if prev_item else 0)
        etapas_vistas = list(prev_item.get("etapas_vistas") or [])
        if cat not in etapas_vistas:
            etapas_vistas.append(cat)

        accion_txt = (
            "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO"
            if graduada
            else ("SEGUIMIENTO_SEMANAL | ROJO_FILTRO_90" if cat == "ROJA" else "SEGUIMIENTO_30D | MADURACION_ETAPA_1")
        )
        dictamen_txt = (
            f"🛡️ Graduada a Pre-Explosión Verde ({etapa_blindaje} • Prob {prob_ia:.1f}% >= 90%)"
            if graduada
            else f"⏳ {cat.title()} en Limpieza ({etapa_blindaje} • Prob {prob_ia:.1f}% < 90% • Día {dias_radar}/30)"
        )

        ficha = {
            "moneda": mon,
            "fecha_inicio": str(prev_item.get("fecha_inicio") or fecha_hoy)[:10],
            "precio_inicio": p_ini,
            "precio_actual": precio,
            "precio_max": p_max,
            "dias_radar": dias_radar,
            "prob_ia": prob_ia,
            "catalogacion": cat,
            "etapa_blindaje": etapa_blindaje,
            "estructura_1d": mtf["estructura_1d"],
            "fib_30d": mtf["fib_30d"],
            "compresion_4h": mtf["compresion_4h"],
            "rsi_1h": mtf["rsi_1h"],
            "vol_ratio_1h": mtf["vol_ratio_1h"],
            "ob_ratio": mtf["ob_ratio"],
            "ventana": eval_res["ventana_corta"],
            "graduada": graduada,
            "avance_seq": round((precio - p_ini) / p_ini, 6) if p_ini > 0 else 0.0,
            "accion_matriz": accion_txt,
            "dictamen": dictamen_txt,
            "etapas_vistas": etapas_vistas,
            "motivo": eval_res["motivo"],
        }

        if graduada:
            graduadas[mon] = ficha
            activas.pop(mon, None)
        else:
            activas[mon] = ficha
            graduadas.pop(mon, None)

        if cat in ("ROJA", "AMARILLA") or prob_ia >= 62.0:
            nuevos_registros.append({
                "fecha": fecha_hoy,
                "periodo": periodo_hoy,
                "nombre_mes": mes_hoy,
                "hora": hora_hoy,
                "moneda": mon,
                "catalogacion": cat,
                "etapa_blindaje": etapa_blindaje,
                "precio_ini": precio,
                "var_24h": _a_float(cand.get("chg_24h")),
                "vol_1h": mtf["vol_ratio_1h"],
                "taker_buy": mtf["taker_buy_pct"],
                "btc_ctx": btc_ctx,
                "precio_max": precio,
                "max_subida": 0.0,
                "max_dd": 0.0,
                "tiempo_pico_h": 0.0,
                "orden_mov": mtf["gatillo_15m"],
                "ret_24h": None,
                "ret_48h": None,
                "estructura_1d": mtf["estructura_1d"],
                "fib": mtf["fib_30d"],
                "rsi_1h": mtf["rsi_1h"],
                "resultado": f"EN_SEGUIMIENTO_30D (Día 0/30)",
                "paso_pre_exp": "SÍ (Pre-Exp)" if graduada else "NO",
                "operada": "NO",
                "origen": "Cazador V7.2.4",
                "filtro_caida": "OK",
                "filtro_falso_verde": "NO_FALSO_VERDE",
                "recurrencia": st["rep"] + 1,
                "rec_ley1": "SI (>=3)" if (st["rep"] + 1) >= 3 else "NO (<3)",
                "escalada": "PARCIAL (🔴)" if cat == "ROJA" else "NO (SOLO VERDE)",
                "clasif_verde": "POTENCIAL_SUBIDA (ALTA >=90%)" if graduada else "POTENCIAL_SUBIDA (MEDIO)",
                "entrega_pre_exp": "APROBADA_A_PRE_EXPLOSION" if graduada else "RETENER_EN_CAZADOR",
                "confluencia": "SÍ (65.5%)" if graduada else "NO",
                "motivo_6_leyes": eval_res["motivo"],
                "ventana_subida": eval_res["ventana_corta"],
            })

    todos_registros = deduplicar_registros(registros_prev + nuevos_registros)
    todos_registros = enriquecer_6_leyes_y_auditar(todos_registros, precios_vivos, ahora)

    activas_list = sorted(activas.values(), key=lambda x: _a_float(x.get("prob_ia")), reverse=True)
    graduadas_list = sorted(graduadas.values(), key=lambda x: _a_float(x.get("prob_ia")), reverse=True)

    historial_perlas["ultima_actualizacion"] = ahora_str
    historial_perlas["activas"] = {x["moneda"]: x for x in activas_list}
    historial_perlas["graduadas"] = {x["moneda"]: x for x in graduadas_list}
    guardar_json(ARCHIVO_HISTORIAL_PERLAS, historial_perlas)

    ganadoras_raw = cargar_json(ARCHIVO_HISTORIAL_GANADORAS, {"ganadoras": []})
    if isinstance(ganadoras_raw, list):
        ganadoras_data = {"ganadoras": [x for x in ganadoras_raw if isinstance(x, dict)]}
    elif isinstance(ganadoras_raw, dict):
        ganadoras_data = dict(ganadoras_raw)
        if not isinstance(ganadoras_data.get("ganadoras"), list):
            ganadoras_data["ganadoras"] = []
    else:
        ganadoras_data = {"ganadoras": []}

    for r in todos_registros:
        if _a_float(r.get("max_subida")) >= 0.08:
            ganadoras_data["ganadoras"].append({
                "moneda": r["moneda"],
                "fecha": r["fecha"],
                "max_subida": r["max_subida"],
                "resultado": r["resultado"],
            })
    guardar_json(ARCHIVO_HISTORIAL_GANADORAS, ganadoras_data)

    construir_workbook_cazador(
        ARCHIVO_EXCEL_PRINCIPAL, todos_registros, activas_list, graduadas_list, btc_ctx, ahora_str
    )
    shutil.copy2(ARCHIVO_EXCEL_PRINCIPAL, ARCHIVO_EXCEL_BACKUP)
    shutil.copy2(ARCHIVO_EXCEL_PRINCIPAL, ARCHIVO_EXCEL_MAESTRO_UNIFICADO)

    prioridad_etapa2 = graduadas_list[:15]
    seguimiento_semanal = [x for x in activas_list if _a_float(x.get("prob_ia")) >= 65.0][:20]
    top_oportunidades = (graduadas_list + activas_list)[:12]

    reporte_ia = {
        "generado_art": ahora_str,
        "btc_contexto": btc_ctx,
        "total_registros": len(todos_registros),
        "total_activas": len(activas_list),
        "total_graduadas": len(graduadas_list),
        "prioridad_etapa2": prioridad_etapa2,
        "seguimiento_semanal": seguimiento_semanal,
        "top_oportunidades": top_oportunidades,
    }
    guardar_json(ARCHIVO_REPORTE_JSON, reporte_ia)

    img_path = generar_grafico_resumen(activas_list, graduadas_list)
    lineas_msg = [
        f"🎯 CAZADOR TÁCTICO V7.2.4 • {ahora_str} ART",
        f"BTC: {btc_ctx} | Activas: {len(activas_list)} | Graduadas (>=90%): {len(graduadas_list)}",
    ]
    if graduadas_list:
        g_txt = ", ".join(f"{g['moneda']} ({_a_float(g['prob_ia']):.1f}%)" for g in graduadas_list[:6])
        lineas_msg.append(f"🛡️ Graduadas Etapa 2: {g_txt}")
    if seguimiento_semanal:
        s_txt = ", ".join(f"{s['moneda']} ({_a_float(s['prob_ia']):.1f}%)" for s in seguimiento_semanal[:6])
        lineas_msg.append(f"⏳ Seguimiento: {s_txt}")

    caption_doc = (
        f"📊 Excel Histórico Cazador Táctico Multi-TF ({fecha_hoy}): "
        f"{len(todos_registros)} señales auditadas | Graduadas >=90% a Etapa 2: {len(graduadas_list)} monedas."
    )
    enviar_telegram(
        "\n".join(lineas_msg),
        ruta_imagen=img_path,
        ruta_excel=ARCHIVO_EXCEL_PRINCIPAL,
        caption_excel=caption_doc,
    )


if __name__ == "__main__":
    main()
