#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT MATRIZ CENTRAL V5.8 • ÚNICA FUENTE DE VERDAD (SINGLE SOURCE OF TRUTH)
Arquitectura de 5 Etapas Limpias para Ejecución Directa del Bot Trader / Gestor:
1. ETAPA 1 • CAZADOR TÁCTICO: Top 10 filtradas (desempate por fase E2 + volumen 24h), marcando Top 5 a E2.
2. ETAPA 2 • PRE-EXPLOSIÓN: Memoria persistente del Pool Verde puro + Amarillas + Rojas (sin mezclar fases).
3. ETAPA 3 • MESA TRADER VERDES (DÍAS): Selección puntual en fase VERDE para compra tranquila en soporte.
4. ETAPA 4 • MESA TRADER ROJAS PRE-GATILLO (HORAS): Las 10 del embudo con lectura real de 5m/BB1H y prioridad P1/P2/P3.
5. ETAPA 5 • RESULTADOS Y AUTOPSIA EN VIVO: Comparativa Ganadoras Binance >=+8% vs. Radar completo.
"""

import os
import re
import sys
import json
import glob
import html
import subprocess
from datetime import datetime, timezone, timedelta

for mod, pkg in [
    ("requests", "requests"),
    ("openpyxl", "openpyxl"),
    ("google.genai", "google-genai"),
]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from google import genai

TZ_ART = timezone(timedelta(hours=-3))

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or "-1003937091631").strip()
TELEGRAM_TOPIC_ID = (os.getenv("TELEGRAM_TOPIC_ID") or "33812").strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()

# Fuentes de entrada de los bots especialistas (E1, E2, E3 y Custodia Gestor)
EXCEL_ETAPA_1 = "HISTORICO_CAZADOR_TACTICO.xlsx"
EXCEL_ETAPA_2_V3 = "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v3.xlsx"
EXCEL_ETAPA_2_ALT = "AUDITORIA_PRE_EXPLOSION.xlsx"
EXCEL_ETAPA_3 = "AUDITORIA_VERDE_GANADORAS.xlsx"
EXCEL_GESTOR = "AUDITORIA_SEMANAL_PRUEBA.xlsx"

JSON_ETAPA_1_IA = "reporte_ia_tactico.json"
JSON_ETAPA_1_PERLAS = "historial_perlas.json"
JSON_ETAPA_2_IA = "reporte_ia_pre_explosion.json"
JSON_ETAPA_3_IA = "reporte_ia_ganadoras.json"
JSON_GESTOR_ESTADO = "estado_gestor_semanal.json"

# Salidas maestras y memoria persistente
EXCEL_MATRIZ_MAESTRA = "MATRIZ_CENTRAL_MAESTRA.xlsx"
JSON_CEREBRO_CENTRAL = "cerebro_matriz_central.json"
JSON_ESTADO_CENTRAL = "estado_matriz_central.json"
JSON_POOL_VERDE = "historial_pool_verde.json"

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]
PESO_FASE = {"ROJO": 3, "AMARILLO": 2, "VERDE": 1}
UMBRAL_BB_COMPRIMIDA_PCT = 6.5
MAX_ORDENES_P2 = 4

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX",
}


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def es_ticker_valido(base: str) -> bool:
    if not base or base in EXCL_BASE:
        return False
    if base.isdigit():
        return False
    if not re.match(r"^[A-Z0-9]+$", base):
        return False
    if re.search(r"(UP|DOWN|BULL|BEAR)$", base) and len(base) > 4:
        return False
    return True


def normalizar_ticker(raw) -> str:
    if raw is None:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    return s if es_ticker_valido(s) else ""


def a_float(val, default=0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if m:
        try:
            return float(m.group(0))
        except Exception:
            return default
    return default


def extraer_bb_pct(bb_str: str):
    if not bb_str:
        return None
    m = re.search(r"(\d+(?:\.\d+)?)\s*%", str(bb_str))
    if m:
        try:
            return float(m.group(1))
        except Exception:
            return None
    return None


def obtener_campo(row: dict, *claves, default=None):
    """Busca una clave en `row` de forma tolerante a mayúsculas, acentos y guiones bajos."""
    if not row:
        return default
    for k in claves:
        if k in row and row[k] is not None and str(row[k]).strip() != "":
            return row[k]
    norm_map = {
        re.sub(r"[^A-Z0-9]", "", str(k).upper()): v
        for k, v in row.items()
        if v is not None and str(v).strip() != ""
    }
    for k in claves:
        nk = re.sub(r"[^A-Z0-9]", "", str(k).upper())
        if nk in norm_map:
            return norm_map[nk]
    return default


def formatear_precio(p: float) -> str:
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


def buscar_archivo(nombre: str) -> str:
    if os.path.exists(nombre):
        return nombre
    encontrados = glob.glob(f"**/{nombre}", recursive=True)
    if encontrados:
        encontrados.sort(key=lambda p: -os.path.getmtime(p))
        return encontrados[0]
    base_sin_ext = os.path.splitext(nombre)[0]
    alt = glob.glob(f"**/{base_sin_ext}*.xlsx", recursive=True)
    if alt:
        alt.sort(key=lambda p: -os.path.getmtime(p))
        return alt[0]
    return ""


def cargar_json(nombre: str) -> dict:
    ruta = buscar_archivo(nombre)
    if not ruta:
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def leer_hoja_excel(wb: openpyxl.Workbook, nombre_hoja: str) -> list:
    if not wb or nombre_hoja not in wb.sheetnames:
        return []
    ws = wb[nombre_hoja]
    hdr_row = None
    headers = []
    claves_clave = {
        "MONEDA", "TICKER", "RANK", "RANK TOP 10", "BLOQUE", "SETUP",
        "PARÁMETRO EVALUADO", "MÉTRICA", "KPI", "ESTADO", "FECHA"
    }
    for r in range(1, min(15, ws.max_row + 1)):
        vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, ws.max_column + 1)]
        if any(v.upper() in claves_clave for v in vals):
            hdr_row = r
            headers = [v if v else f"COL_{i+1}" for i, v in enumerate(vals)]
            break
    if hdr_row is None:
        return []

    filas = []
    for r in range(hdr_row + 1, ws.max_row + 1):
        row_dict = {}
        vacia = True
        for c, h in enumerate(headers, start=1):
            val = ws.cell(r, c).value
            if val is not None and str(val).strip() != "":
                vacia = False
            row_dict[h] = val
        if not vacia:
            filas.append(row_dict)
    return filas


# ==============================================================================
# 1. MERCADO EN VIVO BINANCE (PRECIOS ACTUALES + GANADORAS REALES >= +8%)
# ==============================================================================
def obtener_mercado_vivo() -> tuple:
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})

    activos = set()
    for url in [
        "https://api.binance.com/api/v3/exchangeInfo",
        "https://data-api.binance.vision/api/v3/exchangeInfo",
    ]:
        try:
            r = session.get(url, timeout=12)
            if r.status_code == 200:
                activos = {
                    s["symbol"]
                    for s in r.json().get("symbols", [])
                    if s.get("status") == "TRADING" and s.get("quoteAsset") == "USDT"
                }
                if activos:
                    break
        except Exception:
            continue

    tickers = []
    for url in [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr",
    ]:
        try:
            r = session.get(url, timeout=15)
            if r.status_code == 200 and isinstance(r.json(), list):
                tickers = r.json()
                break
        except Exception:
            continue

    mapa_vivo = {}
    ganadoras_hoy = []
    for t in tickers:
        sym = t.get("symbol", "")
        if not sym.endswith("USDT"):
            continue
        if activos and sym not in activos:
            continue
        tk = normalizar_ticker(sym)
        if not tk:
            continue
        try:
            precio = float(t.get("lastPrice", 0))
            pct = float(t.get("priceChangePercent", 0))
            vol = float(t.get("quoteVolume", 0))
            high = float(t.get("highPrice", 0))
            low = float(t.get("lowPrice", 0))
            if precio <= 0:
                continue
            rango = high - low
            pos_rango = round(((precio - low) / rango) * 100.0, 1) if rango > 0 else 50.0
            info = {
                "symbol": sym,
                "ticker": tk,
                "precio": precio,
                "cambio_24h": round(pct, 2),
                "vol_usdt": round(vol, 2),
                "high": high,
                "low": low,
                "pos_rango": pos_rango,
            }
            mapa_vivo[tk] = info
            if pct >= 8.0 and vol >= 100_000:
                ganadoras_hoy.append(info)
        except Exception:
            continue

    ganadoras_hoy.sort(key=lambda x: (-x["cambio_24h"], -x["vol_usdt"]))
    return mapa_vivo, ganadoras_hoy[:15]


# ==============================================================================
# 2. LECTURA DE ETAPA 1, ETAPA 2, ETAPA 3 Y CUSTODIA GESTOR
# ==============================================================================
def cargar_etapa_1() -> dict:
    ruta_xl = buscar_archivo(EXCEL_ETAPA_1)
    wb = openpyxl.load_workbook(ruta_xl, data_only=True) if ruta_xl else None

    radar_activo = leer_hoja_excel(wb, "2_RADAR_ACTIVO_IA")
    registro_maestro = leer_hoja_excel(wb, "3_REGISTRO_MAESTRO")
    rep_ia = cargar_json(JSON_ETAPA_1_IA)
    perlas = cargar_json(JSON_ETAPA_1_PERLAS)

    monedas_e1 = {}

    for row in radar_activo:
        tk = normalizar_ticker(obtener_campo(row, "MONEDA", "Ticker"))
        if not tk:
            continue
        etapa = str(obtener_campo(row, "ETAPA", "Fase", default="VERDE")).strip().upper()
        blind = a_float(obtener_campo(row, "BLINDAJE %", "Blindaje"), 75.0)
        if blind <= 1.0:
            blind = round(blind * 100.0, 1)
        monedas_e1[tk] = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "etapa": "ROJO" if "ROJ" in etapa else ("AMARILLO" if "AMARILL" in etapa else "VERDE"),
            "blindaje_pct": blind,
            "precio_inicio": a_float(obtener_campo(row, "PRECIO INICIO", "Precio Entrada"), 0.0),
            "estructura_1d": str(obtener_campo(row, "ESTRUCTURA 1D", default="Suelo / Base 1d")).strip(),
            "ventana": str(obtener_campo(row, "VENTANA SIMILITUD", default="2-5 días")).strip(),
            "accion_e1": str(obtener_campo(row, "ACCIÓN MATRIZ", default="")).strip(),
            "dictamen_e1": str(obtener_campo(row, "DICTAMEN ASISTENTE IA", default="")).strip(),
            "en_radar_activo": True,
        }

    for row in registro_maestro:
        tk = normalizar_ticker(obtener_campo(row, "Moneda", "Ticker"))
        if not tk or tk in monedas_e1:
            continue
        cat = str(obtener_campo(row, "Catalogación", "Etapa", default="VERDE")).strip().upper()
        etapa = "ROJO" if "ROJ" in cat else ("AMARILLO" if "AMARILL" in cat else "VERDE")
        monedas_e1[tk] = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "etapa": etapa,
            "blindaje_pct": 85.0 if etapa == "ROJO" else 74.0,
            "precio_inicio": a_float(obtener_campo(row, "Precio Inicial ($)", "Precio Inicio"), 0.0),
            "estructura_1d": str(obtener_campo(row, "Estructura 1D", default="Suelo / Base 1d")).strip(),
            "ventana": str(obtener_campo(row, "Ventana Tiempo Subida (Similitud)", default="2-5 días")).strip(),
            "accion_e1": str(obtener_campo(row, "Entrega a Pre-Explosión (Ley 1)", default="")).strip(),
            "dictamen_e1": str(obtener_campo(row, "Motivo / Diagnóstico 6 Leyes", default="")).strip(),
            "en_radar_activo": False,
        }

    for clave_p in ("graduadas_pre_explosion", "activas", "posta"):
        bloque = perlas.get(clave_p)
        if not isinstance(bloque, dict):
            continue
        for k, info in bloque.items():
            if not isinstance(info, dict):
                continue
            tk = normalizar_ticker(info.get("base") or info.get("symbol") or k)
            if not tk or tk in monedas_e1:
                continue
            et_raw = str(info.get("etapa") or info.get("fase") or "VERDE").upper()
            et = "ROJO" if "ROJ" in et_raw else ("AMARILLO" if "AMARILL" in et_raw else "VERDE")
            blind = a_float(info.get("blindaje_pct") or info.get("prob_conv_est"), 75.0)
            if blind <= 1.0:
                blind = round(blind * 100.0, 1)
            monedas_e1[tk] = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "etapa": et,
                "blindaje_pct": blind,
                "precio_inicio": a_float(info.get("precio_entrada") or info.get("precio_inicial"), 0.0),
                "estructura_1d": str(info.get("estructura_1d") or "Suelo / Base 1d"),
                "ventana": str(info.get("ventana_tiempo_est") or "2-5 días"),
                "accion_e1": "PRIORIDAD_ETAPA_2",
                "dictamen_e1": str(info.get("motivo") or ""),
                "en_radar_activo": True,
            }

    for lista_k in ("prioridad_etapa2", "seguimiento_semanal"):
        for it in rep_ia.get(lista_k) or []:
            if not isinstance(it, dict):
                continue
            tk = normalizar_ticker(it.get("base") or it.get("symbol"))
            if not tk or tk in monedas_e1:
                continue
            et_raw = str(it.get("etapa") or "VERDE").upper()
            et = "ROJO" if "ROJ" in et_raw else ("AMARILLO" if "AMARILL" in et_raw else "VERDE")
            blind = a_float(it.get("blindaje_pct"), 80.0)
            if blind <= 1.0:
                blind = round(blind * 100.0, 1)
            monedas_e1[tk] = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "etapa": et,
                "blindaje_pct": blind,
                "precio_inicio": a_float(it.get("precio_entrada"), 0.0),
                "estructura_1d": str(it.get("estructura_1d") or "Suelo / Base 1d"),
                "ventana": str(it.get("ventana_tiempo_est") or "2-5 días"),
                "accion_e1": "PRIORIDAD_ETAPA_2",
                "dictamen_e1": str(it.get("dictamen") or ""),
                "en_radar_activo": True,
            }

    return {"ok": bool(monedas_e1), "monedas": monedas_e1}


def cargar_etapa_2() -> dict:
    ruta_xl = buscar_archivo(EXCEL_ETAPA_2_V3) or buscar_archivo(EXCEL_ETAPA_2_ALT)
    wb = openpyxl.load_workbook(ruta_xl, data_only=True) if ruta_xl else None

    hoja_contrato = leer_hoja_excel(wb, "0_TOP_OPERATIVO_MATRIZ")
    hoja_resumen = leer_hoja_excel(wb, "8_RESUMEN_VER_AMA_ROJ") or leer_hoja_excel(wb, "7_RESUMEN_VER_AMA_ROJ")
    hoja_5m = leer_hoja_excel(wb, "17_PREGATILLO_5M_FUTURO")
    hoja_cand = leer_hoja_excel(wb, "2_CANDIDATAS_PRE_EXPLOSION")
    rep_e2 = cargar_json(JSON_ETAPA_2_IA)

    mapa_5m = {}
    for row in hoja_5m:
        tk = normalizar_ticker(obtener_campo(row, "Moneda", "Ticker"))
        if not tk:
            continue
        bb_raw = obtener_campo(row, "BB 1H", "BB_Width_1H", "Compresión BB", default="-")
        bb_str = str(bb_raw).strip()
        if bb_str.replace(".", "", 1).isdigit():
            bb_val = float(bb_str)
            bb_str = (
                f"Comprimida ({bb_val:.2f}%)"
                if bb_val <= UMBRAL_BB_COMPRIMIDA_PCT
                else f"Ancho ({bb_val:.2f}%)"
            )
        mapa_5m[tk] = {
            "alineacion_5m": str(obtener_campo(row, "Alineación 5m", "Alineacion_5m", "Score 5m", default="0/4")).strip(),
            "bb_1h": bb_str,
            "estado_5m": str(obtener_campo(row, "Estado Gatillo", "Acción", "Falta_Para_Disparo_5m", default="")).strip(),
        }

    mapa_e2_detalle = {}

    for row in hoja_cand:
        tk = normalizar_ticker(obtener_campo(row, "Moneda", "Ticker"))
        if not tk:
            continue
        info_5m = mapa_5m.get(tk, {})
        bloque_raw = str(obtener_campo(row, "Bloque", "Color", "Fase", default="AMARILLO")).upper()
        col_norm = "ROJO" if "ROJ" in bloque_raw else ("AMARILLO" if "AMARILL" in bloque_raw else "VERDE")
        mapa_e2_detalle[tk] = {
            "ticker": tk,
            "color": col_norm,
            "ruta_colores": str(obtener_campo(row, "Ruta Colores", default="🟢→🟡→🔴" if col_norm == "ROJO" else "🟢→🟡")),
            "potencial_99": a_float(obtener_campo(row, "Precisión (%)", "Score", "Potencial (%)"), 72.0),
            "precio_entrada": a_float(obtener_campo(row, "Precio Actual ($)", "Precio Actual", "Precio Entrada ($)"), 0.0),
            "rsi_1h": a_float(obtener_campo(row, "RSI 1h", "RSI 1H"), 50.0),
            "vol_surge": a_float(obtener_campo(row, "Vol Surge", "Vol_1h"), 1.0),
            "ob_ratio": a_float(obtener_campo(row, "OB Ratio Vivo", "OB Ratio"), 1.15),
            "estructura_1d": str(obtener_campo(row, "Estructura 1D", default="Suelo / Base 1d")),
            "alineacion_5m": info_5m.get("alineacion_5m", "0/4"),
            "bb_1h": info_5m.get("bb_1h", "-"),
        }

    top_10_e2 = []
    if isinstance(rep_e2, dict) and rep_e2.get("top_10_potencial"):
        for it in rep_e2.get("top_10_potencial") or []:
            tk = normalizar_ticker(it.get("ticker") or it.get("symbol"))
            if not tk:
                continue
            info_5m = mapa_5m.get(tk, {})
            prev = mapa_e2_detalle.get(tk, {})
            reg = {
                "ticker": tk,
                "rank_top10": int(a_float(it.get("rank_top10"), len(top_10_e2) + 1)),
                "rank_top5": int(a_float(it.get("rank_top5"), 0)),
                "color": str(it.get("color_actual") or prev.get("color") or "ROJO").upper(),
                "ruta_colores": str(it.get("ruta_colores") or prev.get("ruta_colores") or "🟢→🟡→🔴"),
                "potencial_99": a_float(it.get("score_potencial_99") or it.get("precision_pct"), prev.get("potencial_99", 80.0)),
                "blindaje_e1": a_float(it.get("blindaje_e1"), 80.0),
                "precio_entrada": a_float(it.get("precio_entrada_sug") or it.get("precio_actual"), prev.get("precio_entrada", 0.0)),
                "rsi_1h": a_float(it.get("rsi_1h"), prev.get("rsi_1h", 50.0)),
                "vol_surge": a_float(it.get("vol_surge"), prev.get("vol_surge", 1.0)),
                "ob_ratio": a_float(it.get("ob_ratio_e1"), prev.get("ob_ratio", 1.15)),
                "estructura_1d": str(it.get("estructura_1d") or prev.get("estructura_1d") or "Suelo / Base 1d"),
                "ventana": str(it.get("ventana_tiempo_est") or "0-2 días"),
                "alineacion_5m": str(it.get("alineacion_5m") or info_5m.get("alineacion_5m") or prev.get("alineacion_5m") or "0/4"),
                "bb_1h": str(it.get("bb_1h") or info_5m.get("bb_1h") or prev.get("bb_1h") or "-"),
            }
            top_10_e2.append(reg)
            mapa_e2_detalle[tk] = reg

    if not top_10_e2 and hoja_contrato:
        for row in hoja_contrato:
            tk = normalizar_ticker(obtener_campo(row, "Moneda", "Ticker"))
            if not tk:
                continue
            rk5_raw = str(obtener_campo(row, "Rank Top 5", default="")).strip()
            rk5 = int(a_float(rk5_raw, 0)) if rk5_raw.isdigit() else 0
            info_5m = mapa_5m.get(tk, {})
            prev = mapa_e2_detalle.get(tk, {})
            ruta_c = str(obtener_campo(row, "Ruta Colores", default=prev.get("ruta_colores") or "🟢→🟡→🔴"))
            col_actual = "ROJO" if "🔴" in ruta_c else ("AMARILLO" if "🟡" in ruta_c else prev.get("color", "VERDE"))
            reg = {
                "ticker": tk,
                "rank_top10": int(a_float(obtener_campo(row, "Rank Top 10", "Rank"), len(top_10_e2) + 1)),
                "rank_top5": rk5,
                "color": col_actual,
                "ruta_colores": ruta_c,
                "potencial_99": a_float(obtener_campo(row, "Precisión (%)", "Potencial (%)"), prev.get("potencial_99", 80.0)),
                "blindaje_e1": a_float(obtener_campo(row, "Prob. IA E1 (%)", "Blindaje E1 (%)"), 80.0),
                "precio_entrada": a_float(obtener_campo(row, "Precio Entrada ($)"), prev.get("precio_entrada", 0.0)),
                "rsi_1h": a_float(obtener_campo(row, "RSI 1h"), prev.get("rsi_1h", 50.0)),
                "vol_surge": a_float(obtener_campo(row, "Vol Surge"), prev.get("vol_surge", 1.0)),
                "ob_ratio": a_float(obtener_campo(row, "OB Ratio Vivo", "OB Ratio"), prev.get("ob_ratio", 1.15)),
                "estructura_1d": str(obtener_campo(row, "Estructura 1D", default=prev.get("estructura_1d") or "Suelo / Base 1d")),
                "ventana": str(obtener_campo(row, "Ventana Similitud", default="0-2 días")),
                "alineacion_5m": info_5m.get("alineacion_5m") or prev.get("alineacion_5m") or "0/4",
                "bb_1h": info_5m.get("bb_1h") or prev.get("bb_1h") or "-",
            }
            top_10_e2.append(reg)
            mapa_e2_detalle[tk] = reg

    amarillas = []
    rojas = []
    for row in hoja_resumen:
        tk = normalizar_ticker(obtener_campo(row, "Moneda", "Ticker"))
        if not tk:
            continue
        bloque = str(obtener_campo(row, "Bloque", "Fase", default="")).upper()
        sc = int(round(a_float(obtener_campo(row, "Score / Precisión (%)", "Score / Prob. (%)", "Score"), 75)))
        ruta_c = str(obtener_campo(row, "Ruta Colores", default="🟢→🟡→🔴" if "ROJ" in bloque else "🟢→🟡"))
        item_r = {
            "ticker": tk,
            "precio": a_float(obtener_campo(row, "Precio Actual ($)", "Precio Actual"), 0.0),
            "score": sc,
            "ruta": ruta_c,
        }
        if "ROJ" in bloque:
            rojas.append(item_r)
            info_5m = mapa_5m.get(tk, {})
            prev = mapa_e2_detalle.get(tk, {})
            mapa_e2_detalle[tk] = {
                **prev,
                "ticker": tk,
                "color": "ROJO",
                "ruta_colores": ruta_c,
                "potencial_99": max(float(sc), float(prev.get("potencial_99", 0.0))),
                "precio_entrada": item_r["precio"] or prev.get("precio_entrada", 0.0),
                "alineacion_5m": info_5m.get("alineacion_5m") or prev.get("alineacion_5m") or "0/4",
                "bb_1h": info_5m.get("bb_1h") or prev.get("bb_1h") or "-",
            }
        elif "AMARILL" in bloque:
            amarillas.append(item_r)
            info_5m = mapa_5m.get(tk, {})
            prev = mapa_e2_detalle.get(tk, {})
            mapa_e2_detalle[tk] = {
                **prev,
                "ticker": tk,
                "color": "AMARILLO",
                "ruta_colores": ruta_c,
                "potencial_99": max(float(sc), float(prev.get("potencial_99", 0.0))),
                "precio_entrada": item_r["precio"] or prev.get("precio_entrada", 0.0),
                "alineacion_5m": info_5m.get("alineacion_5m") or prev.get("alineacion_5m") or "0/4",
                "bb_1h": info_5m.get("bb_1h") or prev.get("bb_1h") or "-",
            }

    return {
        "ok": bool(top_10_e2 or amarillas or rojas),
        "top_10_e2": top_10_e2[:10],
        "amarillas": amarillas,
        "rojas": rojas,
        "mapa_5m": mapa_5m,
        "mapa_e2_detalle": mapa_e2_detalle,
        "caida_libre": set(rep_e2.get("perdedoras_caida_libre") or []),
    }


def cargar_etapa_3() -> dict:
    rep_g = cargar_json(JSON_ETAPA_3_IA)
    bonus_map = {}
    for it in rep_g.get("ranking_asistente_ia") or []:
        tk = normalizar_ticker(it.get("ticker") or it.get("symbol"))
        if not tk:
            continue
        bonus_map[tk] = {
            "bonus_matriz": int(a_float(it.get("bonus_matriz"), 0)),
            "veces_mes": int(a_float(it.get("veces_mes"), 0)),
            "segunda_ola": bool(it.get("segunda_ola")),
            "nota_ia": str(it.get("nota_ia") or ""),
        }
    return {"ok": bool(bonus_map), "bonus_map": bonus_map}


def cargar_en_custodia() -> set:
    en_custodia = set()
    est_g = cargar_json(JSON_GESTOR_ESTADO)
    for it in est_g.get("posiciones_abiertas") or est_g.get("activas") or []:
        if isinstance(it, dict):
            tk = normalizar_ticker(it.get("moneda") or it.get("ticker"))
        else:
            tk = normalizar_ticker(it)
        if tk:
            en_custodia.add(tk)

    ruta_xl = buscar_archivo(EXCEL_GESTOR)
    if ruta_xl:
        try:
            wb = openpyxl.load_workbook(ruta_xl, data_only=True)
            for hoja in ("CARTERA_2_TRADERS", "1_CARTERA_ACTIVA", "OPERACIONES"):
                filas = leer_hoja_excel(wb, hoja)
                for r in filas:
                    est = str(obtener_campo(r, "Estado", default="")).upper()
                    if "ABIERTA" in est or "CUSTODIA" in est:
                        tk = normalizar_ticker(obtener_campo(r, "Moneda", "Ticker"))
                        if tk:
                            en_custodia.add(tk)
        except Exception:
            pass
    return en_custodia


# ==============================================================================
# 3. MEMORIA PERSISTENTE DEL POOL VERDE PURO (SIN MEZCLAR AMARILLAS/ROJAS)
# ==============================================================================
def actualizar_pool_verde_persistente(
    etapa1_top10: list,
    etapa1_top5_set: set,
    e2_rojas_set: set,
    e2_amarillas_set: set,
    mapa_vivo: dict,
    fecha_hoy: str,
) -> list:
    pool_data = cargar_json(JSON_POOL_VERDE)
    items = pool_data.get("monedas") if isinstance(pool_data.get("monedas"), dict) else {}

    for m in etapa1_top10:
        tk = m.get("ticker", "")
        if not tk or not es_ticker_valido(tk):
            continue
        vivo = mapa_vivo.get(tk, {})
        p_act = float(vivo.get("precio") or m.get("precio_actual") or m.get("precio_inicio") or 0.0)
        blind_val = float(m.get("blindaje_pct", 75.0))
        ventana_val = m.get("ventana_dias") or m.get("ventana") or "2-5 días"
        est_1d = m.get("estructura_1d") or "Suelo / Base 1d"

        if tk not in items:
            items[tk] = {
                "ticker": tk,
                "fecha_ingreso": fecha_hoy,
                "precio_ingreso": p_act,
                "precio_actual": p_act,
                "var_desde_ingreso_pct": 0.0,
                "elegida_top5_e1": tk in etapa1_top5_set,
                "fase_actual": "VERDE",
                "blindaje_e1": blind_val,
                "estructura_1d": est_1d,
                "ventana_dias": ventana_val,
                "dias_seguimiento": 0,
            }
        else:
            if tk in etapa1_top5_set:
                items[tk]["elegida_top5_e1"] = True
            items[tk]["blindaje_e1"] = max(float(items[tk].get("blindaje_e1", 0)), blind_val)

    pool_verde_puro = []
    for tk, info in list(items.items()):
        if not es_ticker_valido(tk):
            del items[tk]
            continue

        vivo = mapa_vivo.get(tk, {})
        p_act = float(vivo.get("precio") or info.get("precio_actual") or 0.0)
        p_ing = float(info.get("precio_ingreso") or p_act or 0.0)
        var_ing = round(((p_act - p_ing) / p_ing) * 100.0, 2) if p_ing > 0 and p_act > 0 else 0.0

        try:
            d0 = datetime.strptime(info.get("fecha_ingreso", fecha_hoy), "%Y-%m-%d")
            d1 = datetime.strptime(fecha_hoy, "%Y-%m-%d")
            dias = max(0, (d1 - d0).days)
        except Exception:
            dias = 0

        fase = "ROJO" if tk in e2_rojas_set else ("AMARILLO" if tk in e2_amarillas_set else "VERDE")

        if var_ing >= 15.0 or (var_ing <= -8.0 and dias >= 3):
            del items[tk]
            continue

        info["precio_actual"] = p_act
        info["var_desde_ingreso_pct"] = var_ing
        info["fase_actual"] = fase
        info["dias_seguimiento"] = dias
        info["var_24h"] = float(vivo.get("cambio_24h", 0.0))
        info["vol_usdt"] = float(vivo.get("vol_usdt", 0.0))

        if fase == "VERDE":
            pool_verde_puro.append(info)

    pool_verde_puro.sort(
        key=lambda x: (
            not x.get("elegida_top5_e1", False),
            -float(x.get("blindaje_e1", 0)),
            -float(x.get("vol_usdt", 0)),
        )
    )

    try:
        with open(JSON_POOL_VERDE, "w", encoding="utf-8") as f:
            json.dump({"actualizado": fecha_hoy, "monedas": items}, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

    return pool_verde_puro


# ==============================================================================
# 4. MOTOR DE LAS 5 ETAPAS LIMPIAS (V5.8)
# ==============================================================================
def construir_matriz_5_etapas(
    e1: dict, e2: dict, e3: dict, en_custodia: set, mapa_vivo: dict, ganadoras_hoy: list
) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")

    caida_libre = e2.get("caida_libre") or set()
    bonus_e3 = e3.get("bonus_map") or {}
    mapa_e2_det = e2.get("mapa_e2_detalle") or {}
    mapa_5m = e2.get("mapa_5m") or {}

    e2_rojas_set = {x["ticker"] for x in e2.get("rojas", [])} | {
        x["ticker"] for x in e2.get("top_10_e2", []) if x.get("color") == "ROJO"
    }
    e2_amarillas_set = {x["ticker"] for x in e2.get("amarillas", [])} | {
        x["ticker"] for x in e2.get("top_10_e2", []) if x.get("color") == "AMARILLO"
    }

    # ETAPA 1 • CAZADOR TÁCTICO
    def _peso_e2(tk: str) -> int:
        if tk in e2_rojas_set:
            return 3
        if tk in e2_amarillas_set:
            return 2
        return 1

    candidatas_e1 = [
        m
        for m in (e1.get("monedas") or {}).values()
        if m.get("ticker") and es_ticker_valido(m["ticker"]) and m["ticker"] not in caida_libre
    ]
    candidatas_e1.sort(
        key=lambda x: (
            -float(x.get("blindaje_pct", 0)),
            -_peso_e2(x["ticker"]),
            -float(mapa_vivo.get(x["ticker"], {}).get("vol_usdt", 0.0)),
            not x.get("en_radar_activo", False),
        )
    )

    etapa1_top10 = []
    for idx, m in enumerate(candidatas_e1[:10], 1):
        tk = m["ticker"]
        vivo = mapa_vivo.get(tk, {})
        p_act = float(vivo.get("precio") or m.get("precio_inicio") or 0.0)
        pasa_e2 = idx <= 5
        ventana_e1 = m.get("ventana") or "2-5 días"
        etapa1_top10.append({
            "rank": idx,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "elegida_top5": pasa_e2,
            "etiqueta": "⭐ TOP 5 -> PASA A E2" if pasa_e2 else "🟢 FILTRADA E1",
            "blindaje_pct": float(m.get("blindaje_pct", 75.0)),
            "precio_actual": p_act,
            "var_24h": float(vivo.get("cambio_24h", 0.0)),
            "vol_usdt": float(vivo.get("vol_usdt", 0.0)),
            "estructura_1d": m.get("estructura_1d") or "Suelo / Base 1d",
            "ventana": ventana_e1,
            "ventana_dias": ventana_e1,
            "en_custodia": tk in en_custodia,
        })

    etapa1_top5_set = {x["ticker"] for x in etapa1_top10 if x["elegida_top5"]}

    # ETAPA 2 • PRE-EXPLOSIÓN
    pool_verde_puro = actualizar_pool_verde_persistente(
        etapa1_top10, etapa1_top5_set, e2_rojas_set, e2_amarillas_set, mapa_vivo, fecha_hoy
    )

    amarillas_detalle = []
    for a in e2.get("amarillas", []):
        tk = a["ticker"]
        if not es_ticker_valido(tk):
            continue
        vivo = mapa_vivo.get(tk, {})
        amarillas_detalle.append({
            "ticker": tk,
            "precio_actual": float(vivo.get("precio") or a.get("precio", 0.0)),
            "var_24h": float(vivo.get("cambio_24h", 0.0)),
            "score": a.get("score", 75),
            "ruta": a.get("ruta", "🟢→🟡"),
            "elegida_top5_e1": tk in etapa1_top5_set,
        })
    amarillas_detalle.sort(key=lambda x: -float(x.get("score", 0)))

    rojas_detalle = []
    for r in e2.get("rojas", []):
        tk = r["ticker"]
        if not es_ticker_valido(tk):
            continue
        vivo = mapa_vivo.get(tk, {})
        rojas_detalle.append({
            "ticker": tk,
            "precio_actual": float(vivo.get("precio") or r.get("precio", 0.0)),
            "score": r.get("score", 85),
            "ruta": r.get("ruta", "🟢→🟡→🔴"),
            "var_24h": float(vivo.get("cambio_24h", 0.0)),
            "elegida_top5_e1": tk in etapa1_top5_set,
        })
    rojas_detalle.sort(key=lambda x: -float(x.get("score", 0)))

    # ETAPA 3 • MESA TRADER VERDES (HORIZONTE DÍAS)
    candidatas_verdes_dias = [
        p
        for p in pool_verde_puro
        if p.get("fase_actual") == "VERDE"
        and p["ticker"] not in en_custodia
        and float(p.get("precio_actual") or 0.0) > 0
        and float(p.get("var_24h", 0.0)) <= 6.0
    ]
    candidatas_verdes_dias.sort(
        key=lambda x: (
            not x.get("elegida_top5_e1", False),
            -float(x.get("blindaje_e1", 0)),
            -float(x.get("vol_usdt", 0)),
        )
    )

    ordenes_trader_verdes = []
    for idx, v in enumerate(candidatas_verdes_dias[:3], 1):
        tk = v["ticker"]
        p_ent = float(v.get("precio_actual") or 0.0)
        b3 = bonus_e3.get(tk, {})
        horiz = v.get("ventana_dias") or "2-5 días"
        ordenes_trader_verdes.append({
            "orden_id": f"TRV-{fecha_hoy.replace('-', '')}-{idx:02d}",
            "carril": "TRADER_VERDE_DIAS",
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "accion": "COMPRA_SOPORTE_DIAS",
            "horizonte": horiz,
            "precio_entrada": p_ent,
            "limit_escalonada": round(p_ent * 0.985, 8) if p_ent > 0 else 0.0,
            "stop_loss": round(p_ent * 0.958, 8) if p_ent > 0 else 0.0,
            "tp1": round(p_ent * 1.12, 8) if p_ent > 0 else 0.0,
            "tp2": round(p_ent * 1.20, 8) if p_ent > 0 else 0.0,
            "blindaje_e1": float(v.get("blindaje_e1", 75.0)),
            "bonus_e3": b3.get("bonus_matriz", 0),
            "estructura_1d": v.get("estructura_1d") or "Suelo / Base 1d",
            "motivo": f"Verde madurando ({v.get('dias_seguimiento', 0)}d en radar) • {v.get('estructura_1d', 'Base 1d')} • Horizonte {horiz}",
        })

    tickers_verdes_asignados = {o["ticker"] for o in ordenes_trader_verdes}

    # ETAPA 4 • MESA TRADER ROJAS PRE-GATILLO (SIN DUPLICAR ETAPA 3 Y CON FILTRO BB 1H + 5M)
    pool_10_embudo = []
    vistos_pg = set()

    for r in rojas_detalle:
        tk = r["ticker"]
        if len(pool_10_embudo) < 10 and tk not in vistos_pg and tk not in tickers_verdes_asignados:
            vistos_pg.add(tk)
            pool_10_embudo.append(tk)

    for a in amarillas_detalle:
        tk = a["ticker"]
        if len(pool_10_embudo) < 10 and tk not in vistos_pg and tk not in tickers_verdes_asignados:
            vistos_pg.add(tk)
            pool_10_embudo.append(tk)

    for m in etapa1_top10:
        tk = m["ticker"]
        if len(pool_10_embudo) < 10 and tk not in vistos_pg and tk not in tickers_verdes_asignados:
            vistos_pg.add(tk)
            pool_10_embudo.append(tk)

    for p in pool_verde_puro:
        tk = p["ticker"]
        if len(pool_10_embudo) < 10 and tk not in vistos_pg and tk not in tickers_verdes_asignados:
            vistos_pg.add(tk)
            pool_10_embudo.append(tk)

    evaluadas_pregatillo = []
    map_e1_info = {x["ticker"]: x for x in etapa1_top10}

    for tk in pool_10_embudo[:10]:
        vivo = mapa_vivo.get(tk, {})
        det_e2 = mapa_e2_det.get(tk, {})
        det_5m = mapa_5m.get(tk, {})
        det_e1 = map_e1_info.get(tk, {})
        b3 = bonus_e3.get(tk, {})

        p_ent = float(vivo.get("precio") or det_e2.get("precio_entrada") or det_e1.get("precio_actual") or 0.0)
        var_24h = float(vivo.get("cambio_24h", 0.0))
        vol_usdt = float(vivo.get("vol_usdt", 0.0))

        fase_actual = "ROJO" if tk in e2_rojas_set else ("AMARILLO" if tk in e2_amarillas_set else "VERDE")
        ruta_col = det_e2.get("ruta_colores") or (
            "🟢→🟡→🔴" if fase_actual == "ROJO" else ("🟢→🟡" if fase_actual == "AMARILLO" else "🟢")
        )

        base_e2 = float(det_e2.get("potencial_99", 0.0))
        blind_e1 = float(det_e1.get("blindaje_pct", 80.0))
        if base_e2 > 0:
            score_raw = (base_e2 * 0.60) + (blind_e1 * 0.40)
        else:
            bonus_fase = 6.0 if fase_actual == "ROJO" else (3.0 if fase_actual == "AMARILLO" else 0.0)
            score_raw = (blind_e1 * 0.85) + bonus_fase

        alin_5m = str(det_e2.get("alineacion_5m") or det_5m.get("alineacion_5m") or "0/4")
        bb_1h = str(
            det_e2.get("bb_1h")
            or det_5m.get("bb_1h")
            or ("Comprimida" if fase_actual in ("ROJO", "AMARILLO") else "Base 1H")
        )
        bb_val = extraer_bb_pct(bb_1h)
        bb_confirmada_comp = (bb_val is not None) and (bb_val <= UMBRAL_BB_COMPRIMIDA_PCT)
        bb_comprimida_ok = (bb_val is None) or (bb_val <= UMBRAL_BB_COMPRIMIDA_PCT)

        ajuste_bb = 0.0 if bb_comprimida_ok else -4.0
        score_total = round(min(99.9, max(0.0, score_raw + b3.get("bonus_matriz", 0) * 0.15 + ajuste_bb)), 1)
        ya_en_cartera = tk in en_custodia

        evaluadas_pregatillo.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "color": fase_actual,
            "ruta_colores": ruta_col,
            "score_final": score_total,
            "alineacion_5m": alin_5m,
            "bb_1h": bb_1h,
            "bb_confirmada_comp": bb_confirmada_comp,
            "bb_comprimida_ok": bb_comprimida_ok,
            "precio_entrada": p_ent,
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "en_custodia": ya_en_cartera,
            "elegida_top5": tk in etapa1_top5_set,
        })

    evaluadas_pregatillo.sort(
        key=lambda x: (
            not x.get("bb_comprimida_ok", True),
            -float(x["score_final"]),
            -PESO_FASE.get(str(x.get("color", "")).upper(), 1),
            -float(x["vol_usdt"]),
        )
    )

    ordenes_trader_rojas = []
    tabla_10_pregatillo = []
    p2_asignadas = 0

    for idx, it in enumerate(evaluadas_pregatillo, 1):
        tk = it["ticker"]
        p_ent = it["precio_entrada"]
        alin_5m = it["alineacion_5m"]
        ya_en_cartera = it["en_custodia"]
        es_rojo = it["color"] == "ROJO"
        es_amarillo = it["color"] == "AMARILLO"
        gatillo_5m_ok = any(k in alin_5m for k in ("2/4", "3/4", "4/4"))
        bb_ok = it.get("bb_comprimida_ok", True)
        bb_comp_ok = it.get("bb_confirmada_comp", False)

        if ya_en_cartera:
            prioridad = "🔒 EN CUSTODIA"
            modo_entrada = "NO_DUPLICAR"
            limit2 = p_ent
        elif es_rojo and gatillo_5m_ok and bb_ok and idx <= 5:
            prioridad = "P1 • GATILLO INMEDIATO"
            modo_entrada = "50% MARKET + 50% LIMIT (-1.2%)"
            limit2 = round(p_ent * 0.988, 8)
        elif (
            (es_rojo or es_amarillo)
            and bb_comp_ok
            and (gatillo_5m_ok or es_rojo)
            and p2_asignadas < MAX_ORDENES_P2
            and p_ent > 0
        ):
            prioridad = "P2 • LIMIT COMPRESIÓN"
            modo_entrada = "100% LIMIT (-2.0%)"
            limit2 = round(p_ent * 0.980, 8)
            p2_asignadas += 1
        else:
            prioridad = "P3 • VIGILAR GATILLO 5M"
            modo_entrada = "ESPERAR CRUCE 5M"
            limit2 = round(p_ent * 0.975, 8) if p_ent > 0 else 0.0

        fila_pg = {
            "rank": idx,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "prioridad": prioridad,
            "modo_entrada": modo_entrada,
            "color": it["color"],
            "ruta_colores": it["ruta_colores"],
            "score_final": it["score_final"],
            "alineacion_5m": alin_5m,
            "bb_1h": it["bb_1h"],
            "precio_entrada": p_ent,
            "limit_2": limit2,
            "stop_loss": round(p_ent * 0.965, 8) if p_ent > 0 else 0.0,
            "tp1": round(p_ent * 1.155, 8) if p_ent > 0 else 0.0,
            "tp2": round(p_ent * 1.235, 8) if p_ent > 0 else 0.0,
            "var_24h": it["var_24h"],
            "en_custodia": ya_en_cartera,
        }
        tabla_10_pregatillo.append(fila_pg)

        if prioridad.startswith(("P1", "P2")) and not ya_en_cartera and p_ent > 0:
            ordenes_trader_rojas.append({
                "orden_id": f"TRR-{fecha_hoy.replace('-', '')}-{len(ordenes_trader_rojas)+1:02d}",
                "carril": "TRADER_ROJO_PREGATILLO",
                **fila_pg,
            })

    # ETAPA 5 • RESULTADOS Y AUTOPSIA EN VIVO
    set_pool_verde = {x["ticker"] for x in pool_verde_puro}
    set_pregatillo = {x["ticker"] for x in tabla_10_pregatillo}
    set_e1_all = set((e1.get("monedas") or {}).keys())

    autopsia_comparativa = []
    hits_pregatillo = 0
    hits_pool_verde = 0
    hits_cazador_e1 = 0
    hits_totales = 0

    for g in ganadoras_hoy[:10]:
        tk = g["ticker"]
        if tk in set_pregatillo:
            origen = "🔥 CAPTURADA EN PRE-GATILLO (E4)"
            hits_pregatillo += 1
            hits_totales += 1
        elif tk in set_pool_verde:
            origen = "🟢 CAPTURADA EN POOL VERDE (E2/E3)"
            hits_pool_verde += 1
            hits_totales += 1
        elif tk in set_e1_all:
            origen = "🟡 DETECTADA EN CAZADOR (E1)"
            hits_cazador_e1 += 1
            hits_totales += 1
        else:
            origen = "⚪ FUERA DE RADAR (EXPLOSIÓN SÚBITA)"

        autopsia_comparativa.append({
            "ticker": tk,
            "cambio_24h": g["cambio_24h"],
            "precio": g["precio"],
            "vol_m": round(g["vol_usdt"] / 1_000_000, 2),
            "origen_radar": origen,
        })

    ordenes_ejecutables_gestor = ordenes_trader_rojas + ordenes_trader_verdes
    resumen_jefe = (
        f"Corte {ts_art}: Pool Verde puro con {len(pool_verde_puro)} monedas. "
        f"Órdenes ejecutables: {len(ordenes_ejecutables_gestor)} ({len(ordenes_trader_rojas)} Rojas P1/P2 + {len(ordenes_trader_verdes)} Verdes). "
        f"Cobertura ganadoras Binance >=+8%: {hits_totales}/{len(autopsia_comparativa)}."
    )

    if GEMINI_API_KEY and genai is not None and ordenes_ejecutables_gestor:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            prompt = (
                "Sos el Director Ejecutivo de Matriz Central Cripto (Binance Spot). "
                "En máximo 2 líneas directas y sin relleno, da la instrucción operativa del corte:\n"
                f"Verdes (Días): {[x['ticker'] for x in ordenes_trader_verdes]}\n"
                f"Rojas Pre-Gatillo (Horas): {[(x['ticker'], x['prioridad']) for x in ordenes_trader_rojas]}\n"
                f"Autopsia Ganadoras hoy: {hits_totales}/{len(autopsia_comparativa)} detectadas antes."
            )
            for mod in MODELOS_GEMINI:
                try:
                    resp = client.models.generate_content(model=mod, contents=prompt)
                    if resp and resp.text:
                        resumen_jefe = " ".join(resp.text.strip().splitlines())[:280]
                        break
                except Exception:
                    continue
        except Exception:
            pass

    return {
        "version": "V5.8-SINGLE-SOURCE-OF-TRUTH",
        "actualizado_art": ts_art,
        "fecha": fecha_hoy,
        "resumen_jefe": resumen_jefe,
        "ordenes_listas_count": len(ordenes_ejecutables_gestor),
        "ordenes_rojas_count": len(ordenes_trader_rojas),
        "ordenes_verdes_count": len(ordenes_trader_verdes),
        "ordenes_ejecutables": ordenes_ejecutables_gestor,
        "en_custodia_actual": sorted(list(en_custodia)),
        "etapa_1_cazador_top10": etapa1_top10,
        "etapa_2_preexplosion": {
            "pool_verde_continuo": pool_verde_puro,
            "amarillas": amarillas_detalle,
            "rojas": rojas_detalle,
        },
        "etapa_3_mesa_trader_verdes": ordenes_trader_verdes,
        "etapa_4_mesa_trader_rojas": {
            "top_10_priorizadas": tabla_10_pregatillo,
            "ordenes_listas_p1_p2": ordenes_trader_rojas,
        },
        "etapa_5_autopsia_ganadoras": {
            "comparativa_vivo": autopsia_comparativa,
            "total_ganadoras_8pct": len(autopsia_comparativa),
            "capturadas_total": hits_totales,
            "capturadas_pregatillo": hits_pregatillo,
            "capturadas_pool_verde": hits_pool_verde,
            "detectadas_cazador_e1": hits_cazador_e1,
        },
    }


# ==============================================================================
# 5. EXCEL MAESTRO (5 PESTAÑAS LIMPIAS = 5 ETAPAS DEL EMBUDO)
# ==============================================================================
def generar_excel_matriz_maestra(decision: dict) -> str:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    fill_dark = PatternFill("solid", fgColor="0F172A")
    fill_sub = PatternFill("solid", fgColor="1E293B")
    fill_green = PatternFill("solid", fgColor="DCFCE7")
    fill_gold = PatternFill("solid", fgColor="FEF3C7")
    fill_red = PatternFill("solid", fgColor="FEE2E2")
    fill_blue = PatternFill("solid", fgColor="E0F2FE")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")

    font_title = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    font_hdr = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
    font_body = Font(name="Arial", size=9.5, color="0F172A")
    font_bold = Font(name="Arial", size=9.5, bold=True, color="0F172A")

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _estilizar_cabecera(ws, titulo, headers):
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        ws["A1"] = titulo
        ws["A1"].fill, ws["A1"].font = fill_dark, font_title
        ws.row_dimensions[1].height = 26
        for ci, h in enumerate(headers, 1):
            c = ws.cell(3, ci, h)
            c.fill, c.font, c.border = fill_sub, font_hdr, border
            c.alignment = Alignment(horizontal="center", vertical="center")

    ws1 = wb.create_sheet("1_ETAPA1_CAZADOR_10A5")
    hdr1 = ["Rank", "Etiqueta Embudo", "Moneda", "Blindaje %", "Precio Actual ($)", "Var 24h %", "Volumen 24h ($M)", "Estructura 1D", "Horizonte", "Estado Custodia"]
    _estilizar_cabecera(ws1, f"1. ETAPA 1 • CAZADOR TÁCTICO: TOP 10 FILTRADAS -> 5 PASAN A PRE-EXPLOSIÓN ({decision['actualizado_art']})", hdr1)
    for idx, it in enumerate(decision["etapa_1_cazador_top10"], start=4):
        ws1.cell(idx, 1, it["rank"])
        ws1.cell(idx, 2, it["etiqueta"])
        ws1.cell(idx, 3, it["ticker"])
        ws1.cell(idx, 4, it["blindaje_pct"])
        cp = ws1.cell(idx, 5, it["precio_actual"])
        cv = ws1.cell(idx, 6, round(it["var_24h"] / 100.0, 4))
        ws1.cell(idx, 7, round(it.get("vol_usdt", 0.0) / 1_000_000, 2))
        ws1.cell(idx, 8, it["estructura_1d"])
        ws1.cell(idx, 9, it["ventana_dias"])
        ws1.cell(idx, 10, "🔒 EN CARTERA" if it["en_custodia"] else "LIBRE")
        cp.number_format = "$#,##0.00000"
        cv.number_format = "+0.00%;-0.00%;0.00%"
        fl = fill_gold if it["elegida_top5"] else fill_green
        for ci in range(1, len(hdr1) + 1):
            c = ws1.cell(idx, ci)
            c.fill, c.border = fl, border
            c.font = font_bold if ci in (2, 3, 4) else font_body

    ws2 = wb.create_sheet("2_ETAPA2_POOL_VERDE_SEMAFORO")
    hdr2 = ["Moneda", "Fase Actual", "Marca Top 5 E1", "Días en Seguimiento", "Precio Ingreso ($)", "Precio Actual ($)", "Var Acumulada %", "Blindaje E1 %", "Estructura 1D"]
    _estilizar_cabecera(ws2, "2. ETAPA 2 • PRE-EXPLOSIÓN: POOL VERDE ACTIVO + AMARILLAS/ROJAS DE REFERENCIA", hdr2)
    top5_e1_set = {x["ticker"] for x in decision.get("etapa_1_cazador_top10", []) if x.get("elegida_top5")}
    filas_e2 = (
        decision["etapa_2_preexplosion"]["pool_verde_continuo"]
        + [
            {
                "ticker": a["ticker"],
                "fase_actual": "AMARILLO",
                "elegida_top5_e1": bool(a.get("elegida_top5_e1") or a["ticker"] in top5_e1_set),
                "dias_seguimiento": 0,
                "precio_ingreso": a["precio_actual"],
                "precio_actual": a["precio_actual"],
                "var_desde_ingreso_pct": a.get("var_24h", 0.0),
                "blindaje_e1": a.get("score", 75),
                "estructura_1d": a.get("ruta", "🟢→🟡"),
            }
            for a in decision["etapa_2_preexplosion"]["amarillas"]
        ]
        + [
            {
                "ticker": r["ticker"],
                "fase_actual": "ROJO",
                "elegida_top5_e1": bool(r.get("elegida_top5_e1") or r["ticker"] in top5_e1_set),
                "dias_seguimiento": 0,
                "precio_ingreso": r["precio_actual"],
                "precio_actual": r["precio_actual"],
                "var_desde_ingreso_pct": r.get("var_24h", 0.0),
                "blindaje_e1": r.get("score", 85),
                "estructura_1d": r.get("ruta", "🟢→🟡→🔴"),
            }
            for r in decision["etapa_2_preexplosion"]["rojas"]
        ]
    )
    for idx, it in enumerate(filas_e2, start=4):
        ws2.cell(idx, 1, it["ticker"])
        ws2.cell(idx, 2, it["fase_actual"])
        marca_e1 = (
            f"⭐ TOP 5 E1 ({it['fase_actual']})"
            if it.get("elegida_top5_e1")
            else it["fase_actual"]
        )
        ws2.cell(idx, 3, marca_e1)
        ws2.cell(idx, 4, it.get("dias_seguimiento", 0))
        ci1 = ws2.cell(idx, 5, it.get("precio_ingreso", 0.0))
        ci2 = ws2.cell(idx, 6, it.get("precio_actual", 0.0))
        cv = ws2.cell(idx, 7, round(float(it.get("var_desde_ingreso_pct", 0.0)) / 100.0, 4))
        ws2.cell(idx, 8, it.get("blindaje_e1", 0))
        ws2.cell(idx, 9, it.get("estructura_1d", "Suelo / Base 1d"))
        ci1.number_format = "$#,##0.00000"
        ci2.number_format = "$#,##0.00000"
        cv.number_format = "+0.00%;-0.00%;0.00%"
        fl = fill_red if it["fase_actual"] == "ROJO" else (fill_gold if it["fase_actual"] == "AMARILLO" else fill_green)
        for ci in range(1, len(hdr2) + 1):
            c = ws2.cell(idx, ci)
            c.fill, c.border = fl, border
            c.font = font_bold if ci in (1, 2, 3) else font_body

    ws3 = wb.create_sheet("3_ETAPA3_TRADER_VERDES_DIAS")
    hdr3 = ["ID Orden", "Moneda", "Acción", "Horizonte", "Entrada ($)", "Limit Escalonada (-1.5%)", "Stop Loss (-4.2%)", "TP1 (+12%)", "TP2 (+20%)", "Motivo Técnico"]
    _estilizar_cabecera(ws3, "3. ETAPA 3 • MESA TRADER VERDES: COMPRA EN SOPORTE SIN APURO (HORIZONTE DÍAS)", hdr3)
    for idx, o in enumerate(decision["etapa_3_mesa_trader_verdes"], start=4):
        ws3.cell(idx, 1, o["orden_id"])
        ws3.cell(idx, 2, o["ticker"])
        ws3.cell(idx, 3, o["accion"])
        ws3.cell(idx, 4, o["horizonte"])
        for col_i, k in [(5, "precio_entrada"), (6, "limit_escalonada"), (7, "stop_loss"), (8, "tp1"), (9, "tp2")]:
            c = ws3.cell(idx, col_i, o[k])
            c.number_format = "$#,##0.00000"
        ws3.cell(idx, 10, o["motivo"])
        for ci in range(1, len(hdr3) + 1):
            c = ws3.cell(idx, ci)
            c.fill, c.border = fill_green, border
            c.font = font_bold if ci in (1, 2, 5) else font_body

    ws4 = wb.create_sheet("4_ETAPA4_ROJAS_PREGATILLO")
    hdr4 = ["Rank", "Prioridad Compra", "Moneda", "Fase", "Modo Entrada", "Score %", "Alineación 5m", "BB 1H", "Entrada ($)", "Limit2 ($)", "SL (-3.5%)", "TP1 (+15.5%)", "TP2 (+23.5%)"]
    _estilizar_cabecera(ws4, "4. ETAPA 4 • MESA TRADER ROJAS COMPRIMIDAS PRE-GATILLO (10 DEL EMBUDO • HORAS / 1 DÍA ANTES)", hdr4)
    for idx, it in enumerate(decision["etapa_4_mesa_trader_rojas"]["top_10_priorizadas"], start=4):
        ws4.cell(idx, 1, it["rank"])
        ws4.cell(idx, 2, it["prioridad"])
        ws4.cell(idx, 3, it["ticker"])
        ws4.cell(idx, 4, it["color"])
        ws4.cell(idx, 5, it["modo_entrada"])
        ws4.cell(idx, 6, it["score_final"])
        ws4.cell(idx, 7, it["alineacion_5m"])
        ws4.cell(idx, 8, it["bb_1h"])
        for col_i, k in [(9, "precio_entrada"), (10, "limit_2"), (11, "stop_loss"), (12, "tp1"), (13, "tp2")]:
            c = ws4.cell(idx, col_i, it[k])
            c.number_format = "$#,##0.00000"
        fl = fill_red if it["prioridad"].startswith("P1") else (fill_gold if it["prioridad"].startswith("P2") else fill_zebra)
        for ci in range(1, len(hdr4) + 1):
            c = ws4.cell(idx, ci)
            c.fill, c.border = fl, border
            c.font = font_bold if ci in (2, 3, 6, 9) else font_body

    ws5 = wb.create_sheet("5_ETAPA5_AUTOPSIA_GANADORAS")
    hdr5 = ["Rank Binance", "Moneda", "Subida 24h %", "Precio Vivo ($)", "Volumen 24h ($M)", "Cobertura Previa en Nuestro Radar"]
    _estilizar_cabecera(ws5, "5. ETAPA 5 • RESULTADOS EN VIVO: GANADORAS BINANCE (>= +8%) VS MONEDAS COMPRIMIDAS", hdr5)
    for idx, au in enumerate(decision["etapa_5_autopsia_ganadoras"]["comparativa_vivo"], start=4):
        ws5.cell(idx, 1, idx - 3)
        ws5.cell(idx, 2, au["ticker"])
        cg = ws5.cell(idx, 3, round(au["cambio_24h"] / 100.0, 4))
        cp = ws5.cell(idx, 4, au["precio"])
        ws5.cell(idx, 5, au["vol_m"])
        ws5.cell(idx, 6, au["origen_radar"])
        cg.number_format = "+0.00%"
        cp.number_format = "$#,##0.00000"
        fl = fill_green if "CAPTURADA" in au["origen_radar"] else (fill_blue if "DETECTADA" in au["origen_radar"] else fill_zebra)
        for ci in range(1, len(hdr5) + 1):
            c = ws5.cell(idx, ci)
            c.fill, c.border = fl, border
            c.font = font_bold if ci in (2, 6) else font_body

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=12)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(46, max(13, max_len + 3))

    wb.save(EXCEL_MATRIZ_MAESTRA)
    return EXCEL_MATRIZ_MAESTRA


# ==============================================================================
# 6. TELEGRAM: REPORTE EJECUTIVO DE 5 VIÑETAS LIMPIAS
# ==============================================================================
def enviar_telegram_texto(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not texto:
        return
    tid = int((os.getenv("TELEGRAM_TOPIC_ID") or TELEGRAM_TOPIC_ID or "33812").strip())
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": tid,
        "text": texto[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    try:
        res = requests.post(url, json=payload, timeout=20).json()
        if not res.get("ok"):
            print(f"⚠️ Error Telegram en tópico {tid}: {res.get('description')}")
    except Exception as e:
        print(f"⚠️ Error enviando mensaje Telegram Matriz Central: {e}")


def enviar_telegram_documento(ruta: str, caption: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not os.path.exists(ruta):
        return
    tid = int((os.getenv("TELEGRAM_TOPIC_ID") or TELEGRAM_TOPIC_ID or "33812").strip())
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    data = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": tid,
        "caption": caption[:1020],
        "parse_mode": "HTML",
    }
    try:
        with open(ruta, "rb") as doc:
            res = requests.post(url, data=data, files={"document": doc}, timeout=30).json()
            if not res.get("ok"):
                print(f"⚠️ Error enviando Excel en tópico {tid}: {res.get('description')}")
    except Exception as e:
        print(f"⚠️ Error enviando Excel Matriz Central: {e}")


def publicar_reporte_5_etapas(decision: dict, ruta_excel: str) -> None:
    ts = decision["actualizado_art"]
    e1_10 = decision["etapa_1_cazador_top10"]
    e2 = decision["etapa_2_preexplosion"]
    e3_verdes = decision["etapa_3_mesa_trader_verdes"]
    e4_rojas = decision["etapa_4_mesa_trader_rojas"]["top_10_priorizadas"]
    e5 = decision["etapa_5_autopsia_ganadoras"]

    v1_items = [
        f"{'⭐' if x['elegida_top5'] else '•'}<b>{x['ticker']}</b> ({x['blindaje_pct']:.0f}%)"
        for x in e1_10
    ]
    txt_v1 = " | ".join(v1_items) if v1_items else "Sin datos en corte"

    pool_v = e2["pool_verde_continuo"]
    v_str = ", ".join(
        f"{'⭐' if x.get('elegida_top5_e1') else ''}{x['ticker']}({x.get('dias_seguimiento', 0)}d)"
        for x in pool_v[:12]
    ) or "—"
    a_str = ", ".join(
        f"{'⭐' if x.get('elegida_top5_e1') else ''}{x['ticker']}({x['score']}%)"
        for x in e2["amarillas"][:8]
    ) or "—"
    r_str = ", ".join(
        f"{'⭐' if x.get('elegida_top5_e1') else ''}{x['ticker']}({x['score']}%)"
        for x in e2["rojas"][:8]
    ) or "—"

    if e3_verdes:
        lines_v3 = "\n".join(
            f"   • <b>{o['ticker']}</b> | Ent: <code>{formatear_precio(o['precio_entrada'])}</code> | "
            f"SL: <code>{formatear_precio(o['stop_loss'])}</code> | TP1: <code>{formatear_precio(o['tp1'])}</code> ({o['horizonte']})"
            for o in e3_verdes
        )
    else:
        lines_v3 = "   • <i>Sin nuevas entradas Verdes en soporte este corte.</i>"

    lines_v4 = "\n".join(
        f"   {x['rank']}. <b>{x['ticker']}</b> [{html.escape(x['prioridad'])}] | "
        f"Score: <b>{x['score_final']:.1f}%</b> | Ent: <code>{formatear_precio(x['precio_entrada'])}</code> | 5m: <code>{x['alineacion_5m']}</code>"
        for x in e4_rojas[:8]
    ) or "   • <i>Sin candidatas en pre-gatillo.</i>"

    top_cap = [
        f"{x['ticker']}({x['cambio_24h']:+.1f}%)"
        for x in e5["comparativa_vivo"]
        if ("CAPTURADA" in x["origen_radar"] or "DETECTADA" in x["origen_radar"])
    ][:6]
    cap_str = ", ".join(top_cap) if top_cap else "Ninguna aún en ventana"

    msg = (
        f"🧠 <b>MATRIZ CENTRAL • TABLERO EJECUTIVO (5 ETAPAS)</b>\n"
        f"📅 <code>{ts}</code> | 🎯 Órdenes listas Traders: <b>{decision['ordenes_listas_count']}</b> "
        f"(Rojas P1/P2: {decision['ordenes_rojas_count']} + Verdes: {decision['ordenes_verdes_count']})\n\n"
        f"1️⃣ <b>ETAPA 1 • CAZADOR TÁCTICO (Top 10 → ⭐ Top 5 a E2):</b>\n"
        f"{txt_v1}\n\n"
        f"2️⃣ <b>ETAPA 2 • PRE-EXPLOSIÓN (Seguimiento Continuo):</b>\n"
        f"   🟢 <b>Pool Verde ({len(pool_v)} activas):</b> <code>{html.escape(v_str)}</code>\n"
        f"   🟡 <b>Amarillas ({len(e2['amarillas'])}):</b> <code>{html.escape(a_str)}</code>\n"
        f"   🔴 <b>Rojas ({len(e2['rojas'])}):</b> <code>{html.escape(r_str)}</code>\n\n"
        f"3️⃣ <b>ETAPA 3 • TRADER VERDES (Compra Tranquila • Horizonte Días):</b>\n"
        f"{lines_v3}\n\n"
        f"4️⃣ <b>ETAPA 4 • TRADER ROJAS PRE-GATILLO (Horas / 1 Día Antes):</b>\n"
        f"{lines_v4}\n\n"
        f"5️⃣ <b>ETAPA 5 • RESULTADOS GANADORAS BINANCE VS RADAR:</b>\n"
        f"   📊 Cobertura hoy (&gt;=+8%): <b>{e5['capturadas_total']}/{e5['total_ganadoras_8pct']}</b> "
        f"(Pre-Gatillo: {e5['capturadas_pregatillo']} | Pool Verde: {e5['capturadas_pool_verde']} | E1: {e5['detectadas_cazador_e1']})\n"
        f"   🏆 Detectadas antes: <code>{html.escape(cap_str)}</code>"
    )

    enviar_telegram_texto(msg)
    enviar_telegram_documento(
        ruta_excel,
        f"📊 <b>{html.escape(EXCEL_MATRIZ_MAESTRA)}</b> • 5 Etapas Limpias • Órdenes listas: <b>{decision['ordenes_listas_count']}</b> ({ts}).",
    )


# ==============================================================================
# 7. EJECUCIÓN PRINCIPAL
# ==============================================================================
def main():
    inicio = ahora_art()
    print(f"🧠 EJECUTANDO BOT MATRIZ CENTRAL V5.8 - {inicio.strftime('%Y-%m-%d %H:%M:%S')} ART")

    estado_previo = cargar_json(JSON_ESTADO_CENTRAL)
    ordenes_previas = [
        (o.get("ticker"), o.get("carril"), o.get("prioridad", o.get("accion")))
        for o in (estado_previo.get("ordenes_ejecutables") or [])
    ]

    mapa_vivo, ganadoras_hoy = obtener_mercado_vivo()
    e1 = cargar_etapa_1()
    e2 = cargar_etapa_2()
    e3 = cargar_etapa_3()
    en_custodia = cargar_en_custodia()

    decision = construir_matriz_5_etapas(e1, e2, e3, en_custodia, mapa_vivo, ganadoras_hoy)
    print(
        f"✅ Corte completado -> Pool Verde: {len(decision['etapa_2_preexplosion']['pool_verde_continuo'])} | "
        f"Órdenes Verdes (Días): {len(decision['etapa_3_mesa_trader_verdes'])} | "
        f"Órdenes Rojas P1/P2 (Horas): {len(decision['etapa_4_mesa_trader_rojas']['ordenes_listas_p1_p2'])}"
    )

    try:
        with open(JSON_CEREBRO_CENTRAL, "w", encoding="utf-8") as f:
            json.dump(decision, f, ensure_ascii=False, indent=2)
        with open(JSON_ESTADO_CENTRAL, "w", encoding="utf-8") as f:
            json.dump({
                "actualizado_art": decision["actualizado_art"],
                "ordenes_listas_count": decision["ordenes_listas_count"],
                "ordenes_rojas_count": decision["ordenes_rojas_count"],
                "ordenes_verdes_count": decision["ordenes_verdes_count"],
                "ordenes_ejecutables": decision["ordenes_ejecutables"],
                "en_custodia_actual": decision["en_custodia_actual"],
                "resumen_jefe": decision["resumen_jefe"],
            }, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando JSONs contractuales: {e}")

    ruta_excel = generar_excel_matriz_maestra(decision)

    ordenes_actuales = [
        (o.get("ticker"), o.get("carril"), o.get("prioridad", o.get("accion")))
        for o in (decision.get("ordenes_ejecutables") or [])
    ]
    es_manual = os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch"
    es_hora_en_punto = inicio.minute < 15
    hubo_cambios = ordenes_actuales != ordenes_previas

    if es_manual or es_hora_en_punto or hubo_cambios:
        publicar_reporte_5_etapas(decision, ruta_excel)
    else:
        print("🔕 Sin cambios nuevos en órdenes y corte intermedio: JSONs y Excel actualizados silenciosamente.")

    print("🏁 Matriz Central V5.8 finalizada con éxito.")


if __name__ == "__main__":
    main()
