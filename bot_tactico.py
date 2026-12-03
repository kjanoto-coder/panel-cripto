#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETAPA 1 • CAZADOR TÁCTICO V7.2.2
- Blindaje de estructura en historial_perlas.json ('activas' y 'graduadas') para evitar KeyError
  al migrar desde versiones anteriores o recibir registros parciales.
- Corrección del evaluador de fórmulas XML para expresiones con división '/' y funciones anidadas
  (ej. =IF(B5=0,0,COUNTIFS(...)/B5)), asegurando que REBOTE >= +8% (REAL) cachee el valor exacto.
- Blindaje seguro en ordenamiento, hojas Excel, reporte JSON y envío a Telegram.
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
# CONFIGURACIÓN GLOBAL • CAZADOR TÁCTICO V7.2.2 (ETAPA 1)
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TOPIC_ID_TACTICO = (os.getenv("TOPIC_ID_TACTICO") or os.getenv("TOPIC_ID_CENTRAL") or "").strip()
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
SINTETICOS_EXCLUIDOS = {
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


def es_moneda_valida(base_asset: str, precio: float) -> bool:
    base = (base_asset or "").upper().strip()
    if not base or base in STABLECOINS_EXCLUIDAS or base in SINTETICOS_EXCLUIDOS:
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
# EVALUADOR DE FÓRMULAS EXCEL & INYECCIÓN DE CACHÉ XML
# ==============================================================================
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
    m = re.match(r"^\$?([A-Z]+)\$?(\d+)$", ref.strip())
    if not m:
        return None, None
    return _col_to_idx(m.group(1)), int(m.group(2))


def _resolve_range(wb, default_ws, range_expr: str):
    expr = range_expr.strip()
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

    if not col1 or not row1:
        return []
    row2 = min(row2, ws.max_row)
    vals = []
    for r in range(row1, row2 + 1):
        for c in range(col1, col2 + 1):
            vals.append(ws.cell(r, c).value)
    return vals


def _split_args(arg_str: str):
    args, cur, in_q, depth = [], [], False, 0
    for ch in arg_str:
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
    for i, ch in enumerate(expr):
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


def _eval_token(wb, ws, cache: dict, tok: str):
    t = tok.strip()
    if t.startswith('"') and t.endswith('"'):
        return t[1:-1]
    if re.match(r"^-?\d+(?:\.\d+)?$", t):
        return float(t) if "." in t else int(t)
    if "(" in t and t.endswith(")"):
        return _eval_formula(wb, ws, cache, "=" + t)
    col, row = _parse_cell_ref(t)
    if col and row:
        key = (ws.title, row, col)
        if key in cache:
            return cache[key]
        raw = ws.cell(row, col).value
        if isinstance(raw, str) and raw.startswith("="):
            val = _eval_formula(wb, ws, cache, raw)
            cache[key] = val
            return val
        return raw
    return t


def _eval_formula(wb, ws, cache: dict, formula: str):
    f = formula.strip()
    if not f.startswith("="):
        return f
    body = f[1:].strip()

    div_pos = _encontrar_div_top_level(body)
    if div_pos != -1:
        num = _eval_formula(wb, ws, cache, "=" + body[:div_pos])
        den = _eval_formula(wb, ws, cache, "=" + body[div_pos + 1:])
        if isinstance(num, (int, float)) and isinstance(den, (int, float)) and den != 0:
            return round(float(num) / float(den), 6)
        return 0

    if body.startswith("IFERROR(") and body.endswith(")"):
        args = _split_args(body[8:-1])
        val = _eval_formula(wb, ws, cache, "=" + args[0])
        if val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val))):
            return _eval_token(wb, ws, cache, args[1])
        return val

    if body.startswith("IF(") and body.endswith(")"):
        args = _split_args(body[3:-1])
        cond = args[0]
        cond_ok = False
        if cond.startswith("OR(") and cond.endswith(")"):
            sub = _split_args(cond[3:-1])
            cond_ok = any(_eval_cond(wb, ws, cache, s) for s in sub)
        elif cond.startswith("AND(") and cond.endswith(")"):
            sub = _split_args(cond[4:-1])
            cond_ok = all(_eval_cond(wb, ws, cache, s) for s in sub)
        else:
            cond_ok = _eval_cond(wb, ws, cache, cond)
        chosen = args[1] if cond_ok else args[2]
        if chosen.startswith('"') and chosen.endswith('"'):
            return chosen[1:-1]
        return _eval_formula(wb, ws, cache, "=" + chosen)

    if body.startswith("SUM(") and body.endswith(")"):
        vals = _resolve_range(wb, ws, body[4:-1])
        total = 0.0
        for v in vals:
            if isinstance(v, str) and v.startswith("="):
                v = _eval_formula(wb, ws, cache, v)
            if isinstance(v, (int, float)):
                total += float(v)
        return int(total) if total.is_integer() else round(total, 6)

    if body.startswith("AVERAGE(") and body.endswith(")"):
        vals = _resolve_range(wb, ws, body[8:-1])
        nums = [float(v) for v in vals if isinstance(v, (int, float))]
        return round(sum(nums) / len(nums), 6) if nums else 0

    if body.startswith("COUNTIF(") and body.endswith(")"):
        args = _split_args(body[8:-1])
        rng = _resolve_range(wb, ws, args[0])
        crit = _eval_token(wb, ws, cache, args[1])
        return sum(1 for v in rng if _cumple_criterio_excel(v, crit))

    if body.startswith("COUNTIFS(") and body.endswith(")"):
        args = _split_args(body[9:-1])
        pares = []
        for i in range(0, len(args), 2):
            rng = _resolve_range(wb, ws, args[i])
            crit = _eval_token(wb, ws, cache, args[i + 1])
            pares.append((rng, crit))
        if not pares:
            return 0
        n = min(len(p[0]) for p in pares)
        cnt = 0
        for idx in range(n):
            if all(_cumple_criterio_excel(rng[idx], crit) for rng, crit in pares):
                cnt += 1
        return cnt

    if body.startswith("AVERAGEIF(") and body.endswith(")"):
        args = _split_args(body[10:-1])
        rng_c = _resolve_range(wb, ws, args[0])
        crit = _eval_token(wb, ws, cache, args[1])
        rng_v = _resolve_range(wb, ws, args[2])
        n = min(len(rng_c), len(rng_v))
        nums = [float(rng_v[i]) for i in range(n) if _cumple_criterio_excel(rng_c[i], crit) and isinstance(rng_v[i], (int, float))]
        return round(sum(nums) / len(nums), 6) if nums else 0

    if body.startswith("AVERAGEIFS(") and body.endswith(")"):
        args = _split_args(body[11:-1])
        rng_v = _resolve_range(wb, ws, args[0])
        pares = []
        for i in range(1, len(args), 2):
            rng = _resolve_range(wb, ws, args[i])
            crit = _eval_token(wb, ws, cache, args[i + 1])
            pares.append((rng, crit))
        n = min([len(rng_v)] + [len(p[0]) for p in pares])
        nums = []
        for idx in range(n):
            if all(_cumple_criterio_excel(rng[idx], crit) for rng, crit in pares) and isinstance(rng_v[idx], (int, float)):
                nums.append(float(rng_v[idx]))
        return round(sum(nums) / len(nums), 6) if nums else 0

    if body.startswith("ROW()-"):
        offset = int(body.split("-")[1])
        return cache.get("_current_row", 5) - offset

    return _eval_token(wb, ws, cache, body)


def _eval_cond(wb, ws, cache: dict, expr: str) -> bool:
    for op in (">=", "<=", "<>", "=", ">", "<"):
        if op in expr:
            lhs, rhs = expr.split(op, 1)
            lv = _eval_token(wb, ws, cache, lhs)
            rv = _eval_token(wb, ws, cache, rhs)
            if op == "=":
                return lv == rv
            if op == "<>":
                return lv != rv
            if isinstance(lv, (int, float)) and isinstance(rv, (int, float)):
                if op == ">=":
                    return lv >= rv
                if op == "<=":
                    return lv <= rv
                if op == ">":
                    return lv > rv
                if op == "<":
                    return lv < rv
            return False
    return False


def guardar_excel_con_cache_xml(wb: openpyxl.Workbook, ruta_salida: str):
    cache = {}
    for sh_name in wb.sheetnames:
        ws = wb[sh_name]
        for r in range(1, ws.max_row + 1):
            cache["_current_row"] = r
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str) and val.startswith("="):
                    res = _eval_formula(wb, ws, cache, val)
                    cache[(sh_name, r, c)] = res

    tmp_dir = tempfile.mkdtemp()
    tmp_xlsx = os.path.join(tmp_dir, "raw.xlsx")
    wb.save(tmp_xlsx)

    extract_dir = os.path.join(tmp_dir, "extracted")
    with zipfile.ZipFile(tmp_xlsx, "r") as zf:
        zf.extractall(extract_dir)

    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ET.register_namespace("", ns)

    for idx, sh_name in enumerate(wb.sheetnames, start=1):
        sheet_xml = os.path.join(extract_dir, "xl", "worksheets", f"sheet{idx}.xml")
        if not os.path.exists(sheet_xml):
            continue
        tree = ET.parse(sheet_xml)
        root = tree.getroot()
        for c_elem in root.findall(f".//{{{ns}}}c"):
            f_elem = c_elem.find(f"{{{ns}}}f")
            if f_elem is None:
                continue
            coord = c_elem.attrib.get("r", "")
            col, row = _parse_cell_ref(coord)
            if not col or not row:
                continue
            cached_val = cache.get((sh_name, row, col))
            if cached_val is None:
                continue
            v_elem = c_elem.find(f"{{{ns}}}v")
            if v_elem is None:
                v_elem = ET.SubElement(c_elem, f"{{{ns}}}v")
            if isinstance(cached_val, (int, float)):
                if "t" in c_elem.attrib:
                    del c_elem.attrib["t"]
                v_elem.text = str(cached_val)
            else:
                c_elem.attrib["t"] = "str"
                v_elem.text = str(cached_val)
        tree.write(sheet_xml, xml_declaration=True, encoding="UTF-8")

    with zipfile.ZipFile(ruta_salida, "w", zipfile.ZIP_DEFLATED) as zf:
        for foldername, _, filenames in os.walk(extract_dir):
            for filename in filenames:
                filepath = os.path.join(foldername, filename)
                arcname = os.path.relpath(filepath, extract_dir)
                zf.write(filepath, arcname)

    shutil.rmtree(tmp_dir, ignore_errors=True)


# ==============================================================================
# CONSTRUCCIÓN DEL EXCEL MAESTRO DE 7 HOJAS
# ==============================================================================
def construir_excel_7_hojas(registros, activas_30d, graduadas_30d, ahora_str: str, periodo_actual: str):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    font_title = Font(name="Arial", size=13, bold=True, color="FFFFFF")
    font_sub = Font(name="Arial", size=9, italic=True, color="333333")
    font_sec = Font(name="Arial", size=10, bold=True, color="111827")
    font_hdr = Font(name="Arial", size=9, bold=True, color="FFFFFF")
    font_data = Font(name="Arial", size=9, color="111827")
    font_bold = Font(name="Arial", size=9, bold=True, color="111827")

    fill_dark = PatternFill("solid", fgColor="1E293B")
    fill_sub = PatternFill("solid", fgColor="F1F5F9")
    fill_hdr = PatternFill("solid", fgColor="334155")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_green = PatternFill("solid", fgColor="DCFCE7")
    fill_yellow = PatternFill("solid", fgColor="FEF9C3")
    fill_red = PatternFill("solid", fgColor="FEE2E2")

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def estilar_banner(ws, titulo, subtitulo, max_col):
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
        ws.cell(1, 1, titulo).font = font_title
        ws.cell(1, 1).fill = fill_dark
        ws.cell(1, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28
        ws.cell(2, 1, subtitulo).font = font_sub
        ws.cell(2, 1).fill = fill_sub
        ws.cell(2, 1).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 20

    # --------------------------------------------------------------------------
    # HOJA 1: 1_RESUMEN_MENSUAL_IA
    # --------------------------------------------------------------------------
    ws1 = wb.create_sheet("1_RESUMEN_MENSUAL_IA")
    estilar_banner(
        ws1,
        "CAZADOR TÁCTICO • PANEL EJECUTIVO & RESUMEN MENSUAL IA (MULTI-TEMPORALIDAD + AUDITORÍA 30D)",
        f"Consolidación automática de '3_REGISTRO_MAESTRO' ({len(registros):,} señales únicas auditadas). Cambiá el período en B4 para inspeccionar cualquier mes.",
        16,
    )
    ws1.cell(4, 1, "MES SELECCIONADO:").font = font_bold
    ws1.cell(4, 2, periodo_actual).font = Font(name="Arial", size=11, bold=True, color="0F172A")
    ws1.cell(4, 2).fill = fill_yellow
    ws1.cell(4, 2).alignment = Alignment(horizontal="center")
    ws1.cell(4, 3, "◄ Seleccioná el período en B4 (2026-10, 2026-11, 2026-12, etc.) para actualizar dinámicamente los KPI y el desglose.").font = font_sub

    kpis = [
        (1, "SEÑALES DEL MES", "=COUNTIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4)", "#,##0"),
        (3, "VERDES DEL MES", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE")', "#,##0"),
        (5, "SUBIDA MÁX. PROM.", "=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$O$5:$O$5000),0)", "0.0%"),
        (7, "CAÍDA DD PROM.", "=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$P$5:$P$5000),0)", "0.0%"),
        (9, "TIEMPO PICO PROM.", "=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$Q$5:$Q$5000),0)", '0.0" h"'),
        (11, "SUBIÓ 1° (%)", '=IF(A7=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$R$5:$R$5000,"SUBIÓ PRIMERO")/A7)', "0.0%"),
        (13, "EFECTIVIDAD >= +8%", '=IF(A7=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/A7)', "0.0%"),
        (15, "PASARON PRE-EXP / GAN", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$Y$5:$Y$5000,"SÍ*")', "#,##0"),
    ]
    for col, lbl, form, fmt in kpis:
        ws1.merge_cells(start_row=6, start_column=col, end_row=6, end_column=col + 1)
        ws1.merge_cells(start_row=7, start_column=col, end_row=7, end_column=col + 1)
        c_lbl = ws1.cell(6, col, lbl)
        c_lbl.font = font_hdr
        c_lbl.fill = fill_hdr
        c_lbl.alignment = Alignment(horizontal="center")
        c_val = ws1.cell(7, col, form)
        c_val.font = Font(name="Arial", size=12, bold=True, color="0F172A")
        c_val.fill = fill_sub
        c_val.alignment = Alignment(horizontal="center")
        c_val.number_format = fmt

    ws1.cell(9, 1, "1. TABLA MAESTRA MENSUAL DE DATOS REALES (EVOLUCIÓN HISTÓRICA OCTUBRE 2026 – MARZO 2027)").font = font_sec
    hdrs_m = [
        "Período", "Mes", "Total Señales", "Verdes", "Amarillas", "Rojas", "% Verdes",
        "Subida Máx. Prom.", "Caída DD Prom.", "Tiempo Pico Prom.", "Subió 1° (%)",
        "Vol. 1h Prom.", "Taker Buy Prom.", "Señales >= +8%", "Tasa Éxito >= +8%", "Pasaron Pre-Exp / Gan"
    ]
    for c, h in enumerate(hdrs_m, 1):
        cell = ws1.cell(10, c, h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    periodos_tabla = [
        ("2026-10", "Octubre 2026"), ("2026-11", "Noviembre 2026"), ("2026-12", "Diciembre 2026"),
        ("2027-01", "Enero 2027"), ("2027-02", "Febrero 2027"), ("2027-03", "Marzo 2027")
    ]
    for idx, (per, nom) in enumerate(periodos_tabla, start=11):
        ws1.cell(idx, 1, per)
        ws1.cell(idx, 2, nom)
        ws1.cell(idx, 3, f"=COUNTIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{idx})")
        ws1.cell(idx, 4, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE")')
        ws1.cell(idx, 5, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"AMARILLA")')
        ws1.cell(idx, 6, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"ROJA")')
        ws1.cell(idx, 7, f"=IF(C{idx}=0,0,D{idx}/C{idx})")
        ws1.cell(idx, 8, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{idx},'3_REGISTRO_MAESTRO'!$O$5:$O$5000),0)")
        ws1.cell(idx, 9, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{idx},'3_REGISTRO_MAESTRO'!$P$5:$P$5000),0)")
        ws1.cell(idx, 10, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{idx},'3_REGISTRO_MAESTRO'!$Q$5:$Q$5000),0)")
        ws1.cell(idx, 11, f'=IF(C{idx}=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$R$5:$R$5000,"SUBIÓ PRIMERO")/C{idx})')
        ws1.cell(idx, 12, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{idx},'3_REGISTRO_MAESTRO'!$K$5:$K$5000),0)")
        ws1.cell(idx, 13, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,A{idx},'3_REGISTRO_MAESTRO'!$L$5:$L$5000),0)")
        ws1.cell(idx, 14, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")')
        ws1.cell(idx, 15, f"=IF(C{idx}=0,0,N{idx}/C{idx})")
        ws1.cell(idx, 16, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$Y$5:$Y$5000,"SÍ*")')
        for c in range(1, 17):
            ws1.cell(idx, c).font = font_data
            ws1.cell(idx, c).border = border
        for c in (7, 8, 9, 11, 15):
            ws1.cell(idx, c).number_format = "0.0%"

    ws1.cell(17, 1, "ACUM.")
    ws1.cell(17, 2, "TOTAL HISTÓRICO")
    ws1.cell(17, 3, "=SUM(C11:C16)")
    ws1.cell(17, 4, "=SUM(D11:D16)")
    ws1.cell(17, 5, "=SUM(E11:E16)")
    ws1.cell(17, 6, "=SUM(F11:F16)")
    ws1.cell(17, 7, "=IF(C17=0,0,D17/C17)")
    ws1.cell(17, 8, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!O5:O5000),0)")
    ws1.cell(17, 9, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!P5:P5000),0)")
    ws1.cell(17, 10, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!Q5:Q5000),0)")
    ws1.cell(17, 11, '=IF(C17=0,0,COUNTIF(\'3_REGISTRO_MAESTRO\'!R5:R5000,"SUBIÓ PRIMERO")/C17)')
    ws1.cell(17, 12, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!K5:K5000),0)")
    ws1.cell(17, 13, "=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!L5:L5000),0)")
    ws1.cell(17, 14, "=SUM(N11:N16)")
    ws1.cell(17, 15, "=IF(C17=0,0,N17/C17)")
    ws1.cell(17, 16, "=SUM(P11:P16)")
    for c in range(1, 17):
        ws1.cell(17, c).font = font_bold
        ws1.cell(17, c).fill = fill_sub
        ws1.cell(17, c).border = border
    for c in (7, 8, 9, 11, 15):
        ws1.cell(17, c).number_format = "0.0%"

    ws1.cell(19, 1, "2. DESGLOSE POR CATALOGACIÓN DEL MES SELECCIONADO EN B4 (CALIBRACIÓN DE COLORES)").font = font_sec
    hdrs_c = ["Catalogación", "Cant. Señales", "% del Mes", "Subida Máx. Prom.", "Caída DD Prom.", "Tiempo Pico Prom.", "Vol. 1h Prom.", "Señales >= +8%", "Tasa >= +8%"]
    for c, h in enumerate(hdrs_c, 1):
        cell = ws1.cell(20, c, h)
        cell.font = font_hdr
        cell.fill = fill_hdr

    for idx, col_cat in enumerate(["VERDE", "AMARILLA", "ROJA"], start=21):
        ws1.cell(idx, 1, col_cat)
        ws1.cell(idx, 2, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{idx})")
        ws1.cell(idx, 3, f"=IF($B$24=0,0,B{idx}/$B$24)")
        ws1.cell(idx, 4, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$O$5:$O$5000,'3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{idx}),0)")
        ws1.cell(idx, 5, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$P$5:$P$5000,'3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{idx}),0)")
        ws1.cell(idx, 6, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$Q$5:$Q$5000,'3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{idx}),0)")
        ws1.cell(idx, 7, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$K$5:$K$5000,'3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G$5000,A{idx}),0)")
        ws1.cell(idx, 8, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,$B$4,\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")')
        ws1.cell(idx, 9, f"=IF(B{idx}=0,0,H{idx}/B{idx})")
        for c in range(1, 10):
            ws1.cell(idx, c).font = font_data
            ws1.cell(idx, c).border = border
        for c in (3, 4, 5, 9):
            ws1.cell(idx, c).number_format = "0.0%"

    ws1.cell(24, 1, "TOTAL MES")
    ws1.cell(24, 2, "=SUM(B21:B23)")
    ws1.cell(24, 3, "=SUM(C21:C23)")
    ws1.cell(24, 4, "=E7")
    ws1.cell(24, 5, "=G7")
    ws1.cell(24, 6, "=I7")
    ws1.cell(24, 7, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,$B$4,'3_REGISTRO_MAESTRO'!$K$5:$K$5000),0)")
    ws1.cell(24, 8, "=SUM(H21:H23)")
    ws1.cell(24, 9, "=IF(B24=0,0,H24/B24)")
    for c in range(1, 10):
        ws1.cell(24, c).font = font_bold
        ws1.cell(24, c).fill = fill_sub
        ws1.cell(24, c).border = border
    for c in (3, 4, 5, 9):
        ws1.cell(24, c).number_format = "0.0%"

    ws1.cell(26, 1, "3. DICTAMEN ASISTENTE IA • QUÉ MONEDAS TIENEN POTENCIAL REAL Y QUÉ DATO DEL GRÁFICO LO CONFIRMA").font = font_sec
    hdrs_d = ["Moneda", "Veredicto IA", "Prob. IA %", "Dato Gráfico Confirmatorio (1D / 4H / 1H / 15M / OB)", "Destino Operativo"]
    for c, h in enumerate(hdrs_d, 1):
        cell = ws1.cell(27, c, h)
        cell.font = font_hdr
        cell.fill = fill_hdr

    for idx, it in enumerate(activas_30d[:16], start=28):
        prob = _a_float(it.get("prob_ia"), default=50.0)
        if it.get("graduada"):
            vered = "✅ CON POTENCIAL (GRADUADA >=90%)"
            fill_r = fill_green
        elif prob >= 72.0:
            vered = "🌱 POTENCIAL EN MADURACIÓN"
            fill_r = fill_yellow
        else:
            vered = "⏳ SIN CONFIRMACIÓN AÚN (VIGILANCIA 30D)"
            fill_r = fill_zebra

        dato_graf = (
            f"Est: {it.get('estructura_1d', '1d')} | Fib: {_a_float(it.get('fib_30d'), 0.5):.2f} | "
            f"Comp 4H: {_a_float(it.get('compresion_4h'), 1.0):.2f}x | RSI 1h: {_a_float(it.get('rsi_1h'), 50.0):.1f} | "
            f"Vol 1h: {_a_float(it.get('vol_ratio_1h'), 1.0):.2f}x | OB: {_a_float(it.get('ob_ratio'), 1.0):.2f}x"
        )
        ws1.cell(idx, 1, it.get("moneda", "")).font = font_bold
        ws1.cell(idx, 2, vered).font = font_bold
        ws1.cell(idx, 3, round(prob / 100.0, 4)).number_format = "0.0%"
        ws1.cell(idx, 4, dato_graf).font = font_data
        ws1.cell(idx, 5, it.get("accion_matriz", "SEGUIMIENTO_30D")).font = font_data
        for c in range(1, 6):
            ws1.cell(idx, c).fill = fill_r
            ws1.cell(idx, c).border = border

    # --------------------------------------------------------------------------
    # HOJA 2: 2_RADAR_ACTIVO_IA
    # --------------------------------------------------------------------------
    ws2 = wb.create_sheet("2_RADAR_ACTIVO_IA")
    estilar_banner(
        ws2,
        "ASISTENTE IA • ETAPA 1 CAZADOR TÁCTICO (SEGUIMIENTO 30 DÍAS & GRADUACIÓN >= 90%)",
        f"Diagnóstico Global IA ({ahora_str} ART): Base histórica de {len(registros):,} señales auditadas | Seguimiento obligatorio 30 días | Graduación a Pre-Explosión Verde solo si Prob IA >= 90%. Stop óptimo: -3.5%.",
        11,
    )
    hdrs_2 = [
        "MONEDA", "ETAPA", "BLINDAJE %", "PRECIO INICIO", "PRECIO ACTUAL",
        "AVANCE SEQ %", "ESTRUCTURA 1D", "VENTANA SIMILITUD", "STOP SUGERIDO %",
        "ACCIÓN MATRIZ", "DICTAMEN ASISTENTE IA"
    ]
    for c, h in enumerate(hdrs_2, 1):
        cell = ws2.cell(4, c, h)
        cell.font = font_hdr
        cell.fill = fill_hdr

    for idx, it in enumerate(activas_30d, start=5):
        prob = _a_float(it.get("prob_ia"), default=50.0)
        cat = it.get("catalogacion", "VERDE")
        ws2.cell(idx, 1, it.get("moneda", "")).font = font_bold
        ws2.cell(idx, 2, cat).font = font_bold
        ws2.cell(idx, 3, round(prob / 100.0, 4)).number_format = "0.0%"
        ws2.cell(idx, 4, _a_float(it.get("precio_inicio"), default=0.0))
        ws2.cell(idx, 5, _a_float(it.get("precio_actual"), default=0.0))
        ws2.cell(idx, 6, round(_a_float(it.get("avance_seq"), default=0.0), 4)).number_format = "0.00%"
        ws2.cell(idx, 7, it.get("estructura_1d", "1d"))
        ws2.cell(idx, 8, it.get("ventana", "2-4 días"))
        ws2.cell(idx, 9, STOP_OPTIMO_CALIBRADO).number_format = "0.0%"
        ws2.cell(idx, 10, it.get("accion_matriz", "SEGUIMIENTO_30D"))
        ws2.cell(idx, 11, it.get("dictamen", ""))
        fill_fila = fill_green if it.get("graduada") else (fill_red if cat == "ROJA" else (fill_yellow if cat == "AMARILLA" else fill_zebra))
        for c in range(1, 12):
            if c not in (1, 2):
                ws2.cell(idx, c).font = font_data
            ws2.cell(idx, c).fill = fill_fila
            ws2.cell(idx, c).border = border

    # --------------------------------------------------------------------------
    # HOJA 3: 3_REGISTRO_MAESTRO
    # --------------------------------------------------------------------------
    ws3 = wb.create_sheet("3_REGISTRO_MAESTRO")
    fecha_min = registros[0]["fecha"] if registros else ahora_str[:10]
    fecha_max = registros[-1]["fecha"] if registros else ahora_str[:10]
    estilar_banner(
        ws3,
        "CAZADOR TÁCTICO • REGISTRO MAESTRO UNIFICADO (TELEGRAM HISTÓRICO + AUDITORÍA MULTI-TF BINANCE)",
        f"Base única consolidada, deduplicada y auditada ({fecha_min} al {fecha_max} • {len(registros):,} señales únicas).",
        37,
    )
    hdrs_3 = [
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
    for c, h in enumerate(hdrs_3, 1):
        cell = ws3.cell(4, c, h)
        cell.font = font_hdr
        cell.fill = fill_hdr

    for idx, r in enumerate(registros, start=5):
        vals = [
            idx - 4, r["fecha"], r["periodo"], r["nombre_mes"], r["hora"], r["moneda"],
            r["catalogacion"], r["etapa_blindaje"], r["precio_ini"], r["var_24h"],
            r["vol_1h"], r["taker_buy"], r["btc_ctx"], r["precio_max"], r["max_subida"],
            r["max_dd"], r["tiempo_pico_h"], r["orden_mov"], r["ret_24h"], r["ret_48h"],
            r["estructura_1d"], r["fib"], r["rsi_1h"], r["resultado"], r["paso_pre_exp"],
            r["operada"], r["origen"], r["filtro_caida"], r["filtro_falso_verde"],
            r["recurrencia"], r["rec_ley1"], r["escalada"], r["clasif_verde"],
            r["entrega_pre_exp"], r["confluencia"], r["motivo_6_leyes"], r["ventana_subida"]
        ]
        for c, v in enumerate(vals, 1):
            cell = ws3.cell(idx, c, v)
            cell.font = font_data
            if c in (10, 15, 16, 19, 20) and isinstance(v, (int, float)):
                cell.number_format = "0.0%"

    # --------------------------------------------------------------------------
    # HOJA 4: 4_RANKING_MONEDAS
    # --------------------------------------------------------------------------
    ws4 = wb.create_sheet("4_RANKING_MONEDAS")
    estilar_banner(
        ws4,
        "CAZADOR TÁCTICO • RANKING MAESTRO DE MONEDAS ÚNICAS (ACUMULADO HISTÓRICO)",
        "Métricas 100% dinámicas vinculadas a '3_REGISTRO_MAESTRO'. Ordenadas por recurrencia histórica para identificar los mejores runners.",
        22,
    )
    hdrs_4 = [
        "N°", "Moneda", "Rep. Históricas", f"Rep. {MESES_ES.get(periodo_actual[5:7], '')[:3]} {periodo_actual[:4]}",
        "Veces VERDE", "Veces AMARILLA", "Veces ROJA", "% Verdes", "1ª Aparición",
        "Última Aparición", "Mejor Subida (%)", "Peor Caída DD (%)", "Tiempo Prom. Pico (h)",
        "Veces Subió 1°", "Rebotes >= +8%", "Catalogación Dominante", "Diagnóstico / Prioridad",
        "Recurrencia >= 3 (Ley 1)", "Escalada Color (🟢->🟡->🔴)", "Señales Verde Limpias",
        "Confluencia Pre-Exp", "Pase a Pre-Explosión Verde"
    ]
    for c, h in enumerate(hdrs_4, 1):
        cell = ws4.cell(4, c, h)
        cell.font = font_hdr
        cell.fill = fill_hdr

    agrup_mon = defaultdict(list)
    for r in registros:
        agrup_mon[r["moneda"]].append(r)

    ranking_lista = sorted(agrup_mon.items(), key=lambda kv: (-len(kv[1]), kv[0]))
    for idx, (mon, items) in enumerate(ranking_lista, start=5):
        prim_f = min(x["fecha"] for x in items)
        ult_f = max(x["fecha"] for x in items)
        mej_sub = max(_a_float(x["max_subida"]) for x in items)
        peor_dd = min(_a_float(x["max_dd"]) for x in items)
        limpias = sum(1 for x in items if x["entrega_pre_exp"] != "DESCARTADA_MALEZA")
        aprobada = any(x["entrega_pre_exp"] == "APROBADA_A_PRE_EXPLOSION" for x in items)

        ws4.cell(idx, 1, f'=IF(B{idx}="","",ROW()-4)')
        ws4.cell(idx, 2, mon).font = font_bold
        ws4.cell(idx, 3, f'=IF(B{idx}="","",COUNTIF(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx}))')
        ws4.cell(idx, 4, f'=IF(B{idx}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx},\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,"{periodo_actual}"))')
        ws4.cell(idx, 5, f'=IF(B{idx}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE"))')
        ws4.cell(idx, 6, f'=IF(B{idx}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"AMARILLA"))')
        ws4.cell(idx, 7, f'=IF(B{idx}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"ROJA"))')
        ws4.cell(idx, 8, f'=IF(OR(B{idx}="",C{idx}=0),"",E{idx}/C{idx})').number_format = "0.0%"
        ws4.cell(idx, 9, prim_f)
        ws4.cell(idx, 10, ult_f)
        ws4.cell(idx, 11, round(mej_sub, 4)).number_format = "0.0%"
        ws4.cell(idx, 12, round(peor_dd, 4)).number_format = "0.0%"
        ws4.cell(idx, 13, f'=IF(OR(B{idx}="",C{idx}=0),"",IFERROR(AVERAGEIFS(\'3_REGISTRO_MAESTRO\'!$Q$5:$Q$5000,\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx}),0))')
        ws4.cell(idx, 14, f'=IF(OR(B{idx}="",C{idx}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx},\'3_REGISTRO_MAESTRO\'!$R$5:$R$5000,"SUBIÓ PRIMERO"))')
        ws4.cell(idx, 15, f'=IF(OR(B{idx}="",C{idx}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F$5000,B{idx},\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08"))')
        ws4.cell(idx, 16, f'=IF(OR(B{idx}="",C{idx}=0),"",IF(AND(E{idx}>=F{idx},E{idx}>=G{idx}),"VERDE",IF(F{idx}>=G{idx},"AMARILLA","ROJA")))')
        ws4.cell(idx, 17, f'=IF(OR(B{idx}="",C{idx}=0),"",IF(AND(K{idx}>=0.08,N{idx}>=1),"⭐ RUNNER LIMPIO",IF(K{idx}>=0.04,"🟡 MODERADA / SEGUIR","⚪ BAJA TRACCIÓN")))')
        ws4.cell(idx, 18, "SI" if len(items) >= 3 else "NO")
        ws4.cell(idx, 19, "SI (ROJA)" if any(x["catalogacion"] == "ROJA" for x in items) else "SOLO VERDE")
        ws4.cell(idx, 20, limpias)
        ws4.cell(idx, 21, "SÍ (65.5%)" if aprobada else "NO")
        ws4.cell(idx, 22, "APROBADA_A_PRE_EXPLOSION" if aprobada else "RETENER_EN_CAZADOR")
        for c in range(1, 23):
            if c != 2:
                ws4.cell(idx, c).font = font_data
            ws4.cell(idx, c).border = border

    # --------------------------------------------------------------------------
    # HOJA 5: 5_AUDITORIA_SETUPS
    # --------------------------------------------------------------------------
    ws5 = wb.create_sheet("5_AUDITORIA_SETUPS")
    estilar_banner(
        ws5,
        "AUDITORÍA ESTADÍSTICA POR ETAPA, ESTRUCTURA 1D Y RESULTADO REAL • CAZADOR TÁCTICO",
        f"Combina la calibración oficial del bot (Tabla 1) con el conteo dinámico en vivo sobre las {len(registros):,} señales del Registro Maestro (Tabla 2).",
        8,
    )
    ws5.cell(4, 1, f"1. CALIBRACIÓN ESTADÍSTICA DEL BOT (SUBSET CON ETAPA DE RADAR: {len(registros):,} SEÑALES)").font = font_sec
    hdrs_5a = ["SEGMENTO / SETUP", "SEÑALES TOTALES", "REBOTES >=6%", "EFECTIVIDAD %", "MÁX SUBIDA PROM %", "DD PREVIO MEDIANO %", "STOP ÓPTIMO CALIBRADO %"]
    for c, h in enumerate(hdrs_5a, 1):
        ws5.cell(5, c, h).font = font_hdr
        ws5.cell(5, c).fill = fill_hdr

    for idx, row_cal in enumerate(CALIBRACION_OFICIAL, start=6):
        for c, val in enumerate(row_cal, 1):
            cell = ws5.cell(idx, c, val)
            cell.font = font_data
            cell.border = border
            if c in (4, 5, 6, 7):
                cell.number_format = "0.0%"

    ws5.cell(13, 1, f"2. DISTRIBUCIÓN DINÁMICA POR RESULTADO AUDITADO (SOBRE TOTAL UNIFICADO DE {len(registros):,} SEÑALES)").font = font_sec
    hdrs_5b = ["RESULTADO REAL AUDITADO", "CANT. SEÑALES", "% DEL TOTAL", "VERDES", "AMARILLAS", "ROJAS", "SUBIDA MÁX. PROM.", "CAÍDA DD PROM."]
    for c, h in enumerate(hdrs_5b, 1):
        ws5.cell(14, c, h).font = font_hdr
        ws5.cell(14, c).fill = fill_hdr

    resultados_unicos = sorted({r["resultado"] for r in registros})
    for idx, res_nom in enumerate(resultados_unicos, start=15):
        ws5.cell(idx, 1, res_nom)
        ws5.cell(idx, 2, f'=COUNTIF(\'3_REGISTRO_MAESTRO\'!$X$5:$X$5000,A{idx})')
        ws5.cell(idx, 3, f"=IF(COUNTA('3_REGISTRO_MAESTRO'!$A$5:$A$5000)=0,0,B{idx}/COUNTA('3_REGISTRO_MAESTRO'!$A$5:$A$5000))").number_format = "0.0%"
        ws5.cell(idx, 4, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$X$5:$X$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE")')
        ws5.cell(idx, 5, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$X$5:$X$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"AMARILLA")')
        ws5.cell(idx, 6, f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$X$5:$X$5000,A{idx},\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"ROJA")')
        ws5.cell(idx, 7, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$X$5:$X$5000,A{idx},'3_REGISTRO_MAESTRO'!$O$5:$O$5000),0)").number_format = "0.0%"
        ws5.cell(idx, 8, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$X$5:$X$5000,A{idx},'3_REGISTRO_MAESTRO'!$P$5:$P$5000),0)").number_format = "0.0%"
        for c in range(1, 9):
            ws5.cell(idx, c).font = font_data
            ws5.cell(idx, c).border = border

    # --------------------------------------------------------------------------
    # HOJA 6: 6_FILTRO_POTENCIAL_VERDE
    # --------------------------------------------------------------------------
    ws6 = wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")
    estilar_banner(
        ws6,
        "CAZADOR TÁCTICO • EMBUDO EXCLUYENTE 6 LEYES & GRADUACIÓN A PRE-EXPLOSIÓN (>= 90%)",
        "Etapa final de limpieza: solo las monedas en ROJO que superan las 6 Leyes con Probabilidad IA >= 90% pasan a color VERDE en Pre-Explosión.",
        6,
    )
    hdrs_6 = ["ETAPA DEL EMBUDO EXCLUYENTE", "SEÑALES", "% DEL UNIVERSO", "REBOTE >= +8% (REAL)", "BENCHMARK AUDITORÍA", "DESTINO OPERATIVO"]
    for c, h in enumerate(hdrs_6, 1):
        ws6.cell(4, c, h).font = font_hdr
        ws6.cell(4, c).fill = fill_hdr

    filas_6 = [
        ("1. VERDE TOTAL (Universo Bruto 100%)", '=COUNTIF(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE")', "=IF(B5=0,0,B5/B5)", '=IF(B5=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B5)', 0.432, "Universo bruto detectado en Verde (Base 100%)"),
        ("2. PASO 1 • DESCARTADA_MALEZA (Caída / Falso Verde)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"DESCARTADA_MALEZA")', "=IF(B5=0,0,B6/B5)", '=IF(B6=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"DESCARTADA_MALEZA",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B6)', 0.065, "Bloqueada de raíz por Filtro Ley 1 (Vigilancia 30d)"),
        ("3. PASO 2 • RETENER (Sin Escalada ni Confluencia)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"NO")', "=IF(B5=0,0,B7/B5)", '=IF(B7=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"NO",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B7)', 0.206, "En espera de recurrencia o confirmación (30d)"),
        ("4. PASO 3 • CONFLUENCIA PRE-EXP (En Maduración / Rep<3)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"SÍ*")', "=IF(B5=0,0,B8/B5)", '=IF(B8=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"SÍ*",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B8)', 0.655, "Detectada en ambos radares; aguarda escalada >=90%"),
        ("5. PASO 4 • ESCALADA EN CURSO (🟢->🟡 o Rep<3)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"<>NO (SOLO VERDE)")', "=IF(B5=0,0,B9/B5)", '=IF(B9=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF$5000,"<>NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B9)', 0.672, "Momentum iniciado; falta completar Rojo >=90%"),
        ("6. PASO 5 • GRADUADA A PRE-EXPLOSIÓN VERDE (Prob >= 90%)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"APROBADA_A_PRE_EXPLOSION")', "=IF(B5=0,0,B10/B5)", '=IF(B10=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"APROBADA_A_PRE_EXPLOSION",\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")/B10)', 0.698, "Filtro Elite Final (>=90%): Pasa a Verde Pre-Explosión"),
        ("TOTAL CONTROL EMBUDO EXCLUYENTE (Pasos 2 a 6)", "=SUM(B6:B10)", "=SUM(C6:C10)", "=D5", 0.432, "Verificación matemática exacta (Suma = 100,0%)"),
    ]
    for idx, row_6 in enumerate(filas_6, start=5):
        for c, val in enumerate(row_6, 1):
            cell = ws6.cell(idx, c, val)
            cell.font = font_bold if idx in (5, 10, 11) else font_data
            cell.border = border
            if c in (3, 4, 5):
                cell.number_format = "0.0%"

    # --------------------------------------------------------------------------
    # HOJA 7: 7_SEGUIMIENTO_GRADUADAS_30D
    # --------------------------------------------------------------------------
    ws7 = wb.create_sheet("7_SEGUIMIENTO_GRADUADAS_30D")
    ganadoras_grad = sum(1 for g in graduadas_30d if _a_float(g.get("max_subida_det")) >= OBJETIVO_GANADORA_PCT)
    tasa_conv = (ganadoras_grad / len(graduadas_30d) * 100.0) if graduadas_30d else 0.0
    estilar_banner(
        ws7,
        "CAZADOR TÁCTICO • SEGUIMIENTO ACUMULATIVO DE MONEDAS GRADUADAS A PRE-EXPLOSIÓN (OBJETIVO GANADORAS)",
        f"Registro histórico y en vivo de monedas graduadas desde Rojo Cazador (>=90%) a Pre-Explosión Verde: {len(graduadas_30d)} graduadas | {ganadoras_grad} objetivos logrados (>=+10%) | Tasa de conversión a ganadora: {tasa_conv:.1f}%.",
        14,
    )
    hdrs_7 = [
        "N°", "Moneda", "Fecha 1ª Detección", "Precio Detección ($)", "Fecha Graduación (>=90%)",
        "Precio Graduación ($)", "Prob. IA (%)", "¿Pasó por los 3 Colores?", "¿Pasó por Pre-Explosión?",
        "Precio Máx. Alcanzado ($)", "Máx. Subida desde Detec. (%)", "Tiempo Radar -> Ganadora (h)",
        "Tiempo Radar -> Ganadora (d)", "Estado Objetivo (Seguimiento 30d)"
    ]
    for c, h in enumerate(hdrs_7, 1):
        ws7.cell(4, c, h).font = font_hdr
        ws7.cell(4, c).fill = fill_hdr

    for idx, g in enumerate(graduadas_30d, start=5):
        estado_g = str(g.get("estado") or "")
        vals_7 = [
            idx - 4, g.get("moneda", ""), g.get("fecha_det", ""), _a_float(g.get("precio_det")),
            g.get("fecha_grad", ""), _a_float(g.get("precio_grad")), round(_a_float(g.get("prob_ia"), 91.0) / 100.0, 4),
            g.get("paso_3_colores", "PARCIAL (🔴)"), "SÍ (Verde Etapa 2)", _a_float(g.get("precio_max")),
            round(_a_float(g.get("max_subida_det")), 4), round(_a_float(g.get("tiempo_h")), 1),
            round(_a_float(g.get("tiempo_d")), 2), estado_g
        ]
        fill_7 = fill_green if "OBJETIVO LOGRADO" in estado_g else (fill_yellow if "EN SEGUIMIENTO" in estado_g else fill_red)
        for c, v in enumerate(vals_7, 1):
            cell = ws7.cell(idx, c, v)
            cell.font = font_bold if c == 2 else font_data
            cell.fill = fill_7
            cell.border = border
            if c in (7, 11):
                cell.number_format = "0.0%"

    for ws in wb.worksheets:
        ws.freeze_panes = "A5"
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.row <= 2:
                    continue
                val_s = str(cell.value or "")
                if val_s.startswith("="):
                    val_s = "123456.7%"
                max_len = max(max_len, len(val_s))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 48)

    return wb


# ==============================================================================
# GRÁFICO Y NOTIFICACIÓN TELEGRAM
# ==============================================================================
def generar_grafico_similitud(activas_30d, ruta_png="grafico_cazador_tactico.png"):
    top = activas_30d[:10]
    if not top:
        return None
    monedas = [x.get("moneda", "?") for x in top][::-1]
    probs = [_a_float(x.get("prob_ia"), 50.0) for x in top][::-1]
    colores = [
        "#16A34A" if x.get("graduada") else ("#DC2626" if x.get("catalogacion") == "ROJA" else "#F59E0B")
        for x in top
    ][::-1]

    fig, ax = plt.subplots(figsize=(9, 4.8), dpi=140)
    bars = ax.barh(monedas, probs, color=colores, height=0.6)
    ax.axvline(UMBRAL_PROB_GRADUACION, color="#0F172A", linestyle="--", linewidth=1.3, label="Umbral Graduación Etapa 2 (90%)")
    ax.set_xlim(40, 102)
    ax.set_xlabel("Probabilidad IA (%)")
    ax.set_title("Cazador Táctico V7.2.2 • Radar Activo & Corte de Graduación >= 90%")
    ax.grid(axis="x", linestyle=":", alpha=0.5)
    ax.legend(loc="lower right")
    for b, p in zip(bars, probs):
        ax.text(p + 0.8, b.get_y() + b.get_height() / 2, f"{p:.1f}%", va="center", fontsize=8.5, fontweight="bold")
    plt.tight_layout()
    plt.savefig(ruta_png)
    plt.close(fig)
    return ruta_png


def _topic_id_entero():
    if TOPIC_ID_TACTICO and re.match(r"^-?\d+$", TOPIC_ID_TACTICO):
        return int(TOPIC_ID_TACTICO)
    return None


def enviar_telegram_mensaje(texto: str):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto,
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    tid = _topic_id_entero()
    if tid is not None:
        payload["message_thread_id"] = tid
    try:
        requests.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage", json=payload, timeout=15)
    except Exception:
        pass


def enviar_telegram_archivo(ruta_archivo: str, caption: str, es_foto=False):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(ruta_archivo):
        return
    endpoint = "sendPhoto" if es_foto else "sendDocument"
    campo = "photo" if es_foto else "document"
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000]}
    tid = _topic_id_entero()
    if tid is not None:
        data["message_thread_id"] = tid
    try:
        with open(ruta_archivo, "rb") as f:
            requests.post(
                f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/{endpoint}",
                data=data,
                files={campo: f},
                timeout=30,
            )
    except Exception:
        pass


# ==============================================================================
# ORQUESTACIÓN PRINCIPAL
# ==============================================================================
def main():
    ahora = ahora_art()
    fecha_str = ahora.strftime("%Y-%m-%d")
    hora_str = ahora.strftime("%H:%M")
    periodo_str = ahora.strftime("%Y-%m")
    nombre_mes_str = f"{periodo_str} • {MESES_ES.get(ahora.strftime('%m'), '')}"
    ahora_full = ahora.strftime("%Y-%m-%d %H:%M:%S")

    print(f"[{ahora_full} ART] Iniciando Etapa 1 - Cazador Táctico V7.2.2...")

    btc_ctx = obtener_contexto_btc()
    registros_previos = cargar_registros_maestros()
    historial_perlas = cargar_json(ARCHIVO_HISTORIAL_PERLAS, {"activas": {}, "graduadas": {}})
    if not isinstance(historial_perlas, dict):
        historial_perlas = {"activas": {}, "graduadas": {}}
    if not isinstance(historial_perlas.get("activas"), dict):
        historial_perlas["activas"] = {}
    if not isinstance(historial_perlas.get("graduadas"), dict):
        historial_perlas["graduadas"] = {}

    activas_normalizadas = {}
    for k_mon, v_exp in historial_perlas["activas"].items():
        norm = _normalizar_activa(str(k_mon), v_exp, fecha_str)
        if norm["moneda"]:
            activas_normalizadas[norm["moneda"]] = norm
    historial_perlas["activas"] = activas_normalizadas

    stats_por_moneda = defaultdict(lambda: {"rep": 0, "wins": 0})
    for r in registros_previos:
        m = r["moneda"]
        stats_por_moneda[m]["rep"] += 1
        if _a_float(r["max_subida"]) >= 0.08:
            stats_por_moneda[m]["wins"] += 1

    candidatas_raw = escanear_universo_3_bandas()
    precios_vivos = {c["moneda"]: c["precio"] for c in candidatas_raw}

    nuevas_senales = []
    for c in candidatas_raw:
        mtf = analizar_multi_tf(c["symbol"], c["precio"])
        if not mtf:
            continue
        eval_ia = evaluar_probabilidad_y_etapa(c, mtf, stats_por_moneda[c["moneda"]])
        mon = c["moneda"]

        exp = historial_perlas["activas"].get(mon)
        if not isinstance(exp, dict) or _a_float(exp.get("precio_inicio")) <= 0:
            exp = {
                "moneda": mon,
                "fecha_inicio": fecha_str,
                "precio_inicio": c["precio"],
                "precio_max": c["precio"],
                "etapas_vistas": [eval_ia["catalogacion"]],
            }
        else:
            exp["precio_max"] = max(_a_float(exp.get("precio_max"), c["precio"]), c["precio"])
            exp.setdefault("etapas_vistas", [])
            if eval_ia["catalogacion"] not in exp["etapas_vistas"]:
                exp["etapas_vistas"].append(eval_ia["catalogacion"])

        try:
            f_ini_dt = datetime.strptime(str(exp["fecha_inicio"])[:10], "%Y-%m-%d").replace(tzinfo=TZ_ART)
            dias_radar = max((ahora - f_ini_dt).days, 0)
        except Exception:
            dias_radar = 0

        p_ini = _a_float(exp.get("precio_inicio"), c["precio"])
        exp["dias_radar"] = dias_radar
        exp["precio_actual"] = c["precio"]
        exp["prob_ia"] = eval_ia["prob_ia"]
        exp["catalogacion"] = eval_ia["catalogacion"]
        exp["etapa_blindaje"] = eval_ia["etapa_blindaje"]
        exp["estructura_1d"] = mtf["estructura_1d"]
        exp["fib_30d"] = mtf["fib_30d"]
        exp["compresion_4h"] = mtf["compresion_4h"]
        exp["rsi_1h"] = mtf["rsi_1h"]
        exp["vol_ratio_1h"] = mtf["vol_ratio_1h"]
        exp["ob_ratio"] = mtf["ob_ratio"]
        exp["ventana"] = eval_ia["ventana"]
        exp["graduada"] = eval_ia["graduada"]
        exp["avance_seq"] = (c["precio"] - p_ini) / max(p_ini, 1e-12)

        if eval_ia["graduada"]:
            exp["accion_matriz"] = "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO"
            exp["dictamen"] = (
                f"🛡️ Graduada a Pre-Explosión Verde (3⭐⭐⭐ • Prob {eval_ia['prob_ia']:.1f}% >= 90%) | "
                f"{eval_ia['motivo']}"
            )
            if mon not in historial_perlas["graduadas"]:
                historial_perlas["graduadas"][mon] = {
                    "moneda": mon,
                    "fecha_det": exp["fecha_inicio"],
                    "precio_det": p_ini,
                    "fecha_grad": fecha_str,
                    "precio_grad": c["precio"],
                    "prob_ia": eval_ia["prob_ia"],
                }
        else:
            exp["accion_matriz"] = (
                "SEGUIMIENTO_SEMANAL | ROJO_FILTRO_90"
                if eval_ia["catalogacion"] == "ROJA"
                else "SEGUIMIENTO_30D | MADURACION_ETAPA_1"
            )
            exp["dictamen"] = (
                f"⏳ {eval_ia['catalogacion'].title()} en Limpieza ({eval_ia['etapa_blindaje']} • "
                f"Prob {eval_ia['prob_ia']:.1f}% < 90% • Día {dias_radar}/30) | "
                f"Aún no gradúa a Pre-Explosión: {eval_ia['motivo']}"
            )

        historial_perlas["activas"][mon] = _normalizar_activa(mon, exp, fecha_str)

        nuevas_senales.append({
            "fecha": fecha_str,
            "periodo": periodo_str,
            "nombre_mes": nombre_mes_str,
            "hora": hora_str,
            "moneda": mon,
            "catalogacion": eval_ia["catalogacion"],
            "etapa_blindaje": eval_ia["etapa_blindaje"],
            "precio_ini": c["precio"],
            "var_24h": round(c["chg_24h"] / 100.0, 6),
            "vol_1h": mtf["vol_ratio_1h"],
            "taker_buy": mtf["taker_buy_pct"],
            "btc_ctx": btc_ctx,
            "precio_max": c["precio"],
            "max_subida": 0.0,
            "max_dd": 0.0,
            "tiempo_pico_h": 0.0,
            "orden_mov": "LATERAL",
            "ret_24h": None,
            "ret_48h": None,
            "estructura_1d": mtf["estructura_1d"],
            "fib": mtf["fib_30d"],
            "rsi_1h": mtf["rsi_1h"],
            "resultado": f"EN_SEGUIMIENTO_30D (Día {dias_radar}/30)",
            "paso_pre_exp": "SÍ (Graduada >=90%)" if eval_ia["graduada"] else "NO",
            "operada": "NO",
            "origen": "Bot V7.2.2",
            "filtro_caida": "OK",
            "filtro_falso_verde": "NO_FALSO_VERDE",
            "recurrencia": stats_por_moneda[mon]["rep"] + 1,
            "rec_ley1": "SI (>=3)" if (stats_por_moneda[mon]["rep"] + 1) >= 3 else "NO (<3)",
            "escalada": "NO (SOLO VERDE)",
            "clasif_verde": "POTENCIAL_SUBIDA (ALTA >=90%)" if eval_ia["graduada"] else "POTENCIAL_SUBIDA (MEDIO)",
            "entrega_pre_exp": "APROBADA_A_PRE_EXPLOSION" if eval_ia["graduada"] else "RETENER_EN_CAZADOR",
            "confluencia": "SÍ (65.5%)" if eval_ia["graduada"] else "NO",
            "motivo_6_leyes": eval_ia["motivo"],
            "ventana_subida": eval_ia["ventana_corta"],
        })

    activas_filtradas = {}
    for mon, exp in historial_perlas["activas"].items():
        norm = _normalizar_activa(mon, exp, fecha_str)
        try:
            f_dt = datetime.strptime(norm["fecha_inicio"], "%Y-%m-%d").replace(tzinfo=TZ_ART)
            dias_radar = max((ahora - f_dt).days, 0)
        except Exception:
            dias_radar = 0
        if dias_radar <= DIAS_SEGUIMIENTO_OBLIGATORIO:
            norm["dias_radar"] = dias_radar
            activas_filtradas[norm["moneda"]] = norm
    historial_perlas["activas"] = activas_filtradas

    todos_registros = deduplicar_registros(registros_previos + nuevas_senales)
    todos_registros = enriquecer_6_leyes_y_auditar(todos_registros, precios_vivos, ahora)

    por_mon_hist = defaultdict(list)
    for r in todos_registros:
        por_mon_hist[r["moneda"]].append(r)

    for mon, items in por_mon_hist.items():
        if any(x["entrega_pre_exp"] == "APROBADA_A_PRE_EXPLOSION" for x in items) and mon not in historial_perlas["graduadas"]:
            prim = min(items, key=lambda z: (z["fecha"], z["hora"]))
            rojas = [z for z in items if z["catalogacion"] == "ROJA"]
            grad_it = rojas[-1] if rojas else items[-1]
            historial_perlas["graduadas"][mon] = {
                "moneda": mon,
                "fecha_det": prim["fecha"],
                "precio_det": prim["precio_ini"],
                "fecha_grad": grad_it["fecha"],
                "precio_grad": grad_it["precio_ini"],
                "prob_ia": 91.0,
            }

    graduadas_lista = []
    for mon, g in historial_perlas["graduadas"].items():
        if not isinstance(g, dict):
            continue
        items = por_mon_hist.get(mon, [])
        p_det = _a_float(g.get("precio_det"), default=0.0)
        if not es_moneda_valida(mon, p_det):
            continue
        p_max = max(
            [p_det]
            + [_a_float(x.get("precio_max"), p_det) for x in items]
            + ([precios_vivos[mon]] if mon in precios_vivos else [])
        )
        subida_det = (p_max - p_det) / max(p_det, 1e-12)
        t_h = max([_a_float(x.get("tiempo_pico_h"), 0.0) for x in items] or [0.0])
        colores_m = {x["catalogacion"] for x in items}
        if {"VERDE", "AMARILLA", "ROJA"}.issubset(colores_m):
            p3 = "SÍ (🟢→🟡→🔴)"
        elif "VERDE" in colores_m and "ROJA" in colores_m:
            p3 = "PARCIAL (🟢→🔴)"
        elif "AMARILLA" in colores_m and "ROJA" in colores_m:
            p3 = "PARCIAL (🟡→🔴)"
        else:
            p3 = "PARCIAL (🔴)"

        try:
            fg_dt = datetime.strptime(str(g.get("fecha_grad", fecha_str))[:10], "%Y-%m-%d").replace(tzinfo=TZ_ART)
            dias_desde_grad = max((ahora - fg_dt).days, 0)
        except Exception:
            dias_desde_grad = 30

        if subida_det >= OBJETIVO_GANADORA_PCT:
            est_obj = "🏆 OBJETIVO LOGRADO (GANADORA >=+10%)"
        elif dias_desde_grad <= DIAS_SEGUIMIENTO_OBLIGATORIO:
            est_obj = f"⏳ EN SEGUIMIENTO (DÍA {dias_desde_grad}/30)"
        else:
            est_obj = "❌ NO CUMPLIÓ EN 30 DÍAS"

        graduadas_lista.append({
            "moneda": mon,
            "fecha_det": str(g.get("fecha_det") or fecha_str)[:10],
            "precio_det": p_det,
            "fecha_grad": str(g.get("fecha_grad") or fecha_str)[:10],
            "precio_grad": _a_float(g.get("precio_grad"), p_det),
            "prob_ia": _a_float(g.get("prob_ia"), 91.0),
            "paso_3_colores": p3,
            "precio_max": p_max,
            "max_subida_det": subida_det,
            "tiempo_h": t_h,
            "tiempo_d": t_h / 24.0,
            "estado": est_obj,
        })
    graduadas_lista.sort(key=lambda x: x["fecha_grad"], reverse=True)

    activas_ordenadas = sorted(
        historial_perlas["activas"].values(),
        key=lambda x: (
            0 if _normalizar_catalogacion(x) == "ROJA" else (1 if _normalizar_catalogacion(x) == "AMARILLA" else 2),
            -_normalizar_prob_ia(x),
        ),
    )

    guardar_json(ARCHIVO_HISTORIAL_PERLAS, historial_perlas)
    ganadoras_json = [g for g in graduadas_lista if "OBJETIVO LOGRADO" in g["estado"]]
    guardar_json(ARCHIVO_HISTORIAL_GANADORAS, ganadoras_json)

    prioridad_etapa2 = [x for x in activas_ordenadas if bool(x.get("graduada"))]
    seguimiento_semanal = [x for x in activas_ordenadas if not bool(x.get("graduada"))]

    top_oportunidades_e4 = [
        {
            "symbol": f"{x['moneda']}USDT",
            "moneda": x["moneda"],
            "score": _normalizar_prob_ia(x),
            "probabilidad": _normalizar_prob_ia(x),
            "decision": "COMPRAR" if x.get("graduada") else ("VIGILAR" if _normalizar_catalogacion(x) == "ROJA" else "ESPERA"),
            "etapa": _normalizar_catalogacion(x),
            "motivo": str(x.get("dictamen") or ""),
        }
        for x in activas_ordenadas[:20]
    ]

    reporte_contrato = {
        "timestamp_art": ahora_full,
        "version": "V7.2.2",
        "btc_contexto": btc_ctx,
        "umbral_graduacion": UMBRAL_PROB_GRADUACION,
        "dias_seguimiento": DIAS_SEGUIMIENTO_OBLIGATORIO,
        "total_historico": len(todos_registros),
        "prioridad_etapa2": prioridad_etapa2,
        "seguimiento_semanal": seguimiento_semanal[:30],
        "top_oportunidades": top_oportunidades_e4,
    }
    guardar_json(ARCHIVO_REPORTE_JSON, reporte_contrato)

    wb = construir_excel_7_hojas(todos_registros, activas_ordenadas, graduadas_lista, ahora_full, periodo_str)
    guardar_excel_con_cache_xml(wb, ARCHIVO_EXCEL_PRINCIPAL)
    shutil.copy2(ARCHIVO_EXCEL_PRINCIPAL, ARCHIVO_EXCEL_BACKUP)
    shutil.copy2(ARCHIVO_EXCEL_PRINCIPAL, ARCHIVO_EXCEL_MAESTRO_UNIFICADO)

    ruta_png = generar_grafico_similitud(activas_ordenadas)
    if ruta_png:
        enviar_telegram_archivo(
            ruta_png,
            f"🎯 CAZADOR TÁCTICO V7.2.2 • {ahora_full} ART\nGraduadas >=90% a Etapa 2: {len(prioridad_etapa2)} | En vigilancia 30d: {len(seguimiento_semanal)}",
            es_foto=True,
        )

    rojas_txt = "\n".join(
        f"• <b>{x['moneda']}</b> ({_normalizar_prob_ia(x):.1f}%) → {'✅ GRADUADA ETAPA 2' if x.get('graduada') else '⏳ Limpieza <90%'}"
        for x in activas_ordenadas if _normalizar_catalogacion(x) == "ROJA"
    )[:1200] or "• Sin rojas activas en este corte"

    resumen_tg = (
        f"🛰️ <b>ETAPA 1 • CAZADOR TÁCTICO V7.2.2</b>\n"
        f"🕒 {ahora_full} ART | BTC: <b>{btc_ctx}</b>\n"
        f"📊 Base Auditada: <b>{len(todos_registros):,}</b> señales | Activas 30d: <b>{len(activas_ordenadas)}</b>\n\n"
        f"🔴 <b>BLOQUE ROJO (Corte Graduación >= 90%):</b>\n{rojas_txt}"
    )
    enviar_telegram_mensaje(resumen_tg)
    enviar_telegram_archivo(
        ARCHIVO_EXCEL_PRINCIPAL,
        f"📒 HISTORICO_CAZADOR_TACTICO.xlsx ({len(todos_registros):,} registros • 7 hojas auditadas)",
        es_foto=False,
    )
    print(f"[{ahora_full} ART] Ejecución V7.2.2 completada con éxito.")


if __name__ == "__main__":
    main()
