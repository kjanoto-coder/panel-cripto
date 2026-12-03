#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT MATRIZ CENTRAL V4.0 (CEREBRO EJECUTIVO • CONEXIÓN REAL E1 + E2 + E3 + TOP 10 -> TOP 5)
- Lee directamente las pestañas reales vigentes de los 3 Excel del ecosistema:
    * Etapa 1: HISTORICO_CAZADOR_TACTICO.xlsx (2_RADAR_ACTIVO_IA, 3_REGISTRO_MAESTRO) + reporte_ia_tactico.json + historial_perlas.json
    * Etapa 2: AUDITORIA_PRE_EXPLOSION.xlsx (0_TOP_OPERATIVO_MATRIZ, 7_RESUMEN_VER_AMA_ROJ, 7_CHECKLIST_POTENCIAL, 8_CORTE_NUEVO_CRUZADO) + reporte_ia_pre_explosion.json
    * Etapa 3: AUDITORIA_VERDE_GANADORAS.xlsx (ASISTENTE_IA_GANADORAS, PARAMETROS_RADAR, DETALLE_OPERACIONES, CRUCE_Y_PATRONES) + reporte_ia_ganadoras.json
- Consume sin fricción el embudo Top 10 Potencial (99%) -> Top 5 Rojas Comprimidas Listas para Operar.
- Asigna órdenes ejecutables a Traders libres, vigilancia de compresión a Asistentes y reporte completo al Jefe.
- Exporta MATRIZ_CENTRAL_MAESTRA.xlsx, cerebro_matriz_central.json y estado_matriz_central.json.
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
    ("google.genai", "google-genai")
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
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (
    os.getenv("TOPIC_ID_CENTRAL")
    or os.getenv("TELEGRAM_MESSAGE_THREAD_ID")
    or "2"
).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()

# Fuentes de Etapa 1, 2 y 3 (Excel + JSON)
EXCEL_ETAPA_1 = "HISTORICO_CAZADOR_TACTICO.xlsx"
EXCEL_ETAPA_2 = "AUDITORIA_PRE_EXPLOSION.xlsx"
EXCEL_ETAPA_3 = "AUDITORIA_VERDE_GANADORAS.xlsx"

JSON_ETAPA_1_IA = "reporte_ia_tactico.json"
JSON_ETAPA_1_PERLAS = "historial_perlas.json"
JSON_ETAPA_2_IA = "reporte_ia_pre_explosion.json"
JSON_ETAPA_3_IA = "reporte_ia_ganadoras.json"
JSON_HIST_GANADORAS = "historial_ganadoras.json"

# Salidas maestras de Matriz Central
EXCEL_MATRIZ_MAESTRA = "MATRIZ_CENTRAL_MAESTRA.xlsx"
JSON_CEREBRO_CENTRAL = "cerebro_matriz_central.json"
JSON_ESTADO_CENTRAL = "estado_matriz_central.json"

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX"
}

TRADERS_NOMBRES = [
    "Trader 1 (Ruptura)",
    "Trader 2 (Rebote)",
    "Trader 3 (Compresión)",
    "Trader 4 (Segunda Ola)",
    "Trader 5 (Reserva)"
]


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def es_ticker_valido(base: str) -> bool:
    if not base or base in EXCL_BASE:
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
        "PARÁMETRO EVALUADO", "MÉTRICA", "KPI"
    }
    for r in range(1, min(12, ws.max_row + 1)):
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
# 1. MERCADO EN VIVO BINANCE (PARA PRECIOS ACTUALES Y AUTOPSIA RETROSPECTIVA)
# ==============================================================================
def obtener_mercado_vivo() -> tuple:
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})

    activos = set()
    for url in [
        "https://api.binance.com/api/v3/exchangeInfo",
        "https://data-api.binance.vision/api/v3/exchangeInfo"
    ]:
        try:
            r = session.get(url, timeout=10)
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
        "https://data-api.binance.vision/api/v3/ticker/24hr"
    ]:
        try:
            r = session.get(url, timeout=12)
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
                "pos_rango": pos_rango
            }
            mapa_vivo[tk] = info
            if pct >= 10.0 and vol >= 100_000:
                ganadoras_hoy.append(info)
        except Exception:
            continue

    ganadoras_hoy.sort(key=lambda x: (-x["cambio_24h"], -x["vol_usdt"]))
    return mapa_vivo, ganadoras_hoy[:15]


# ==============================================================================
# 2. LECTURA UNIFICADA DE ETAPA 1, ETAPA 2 Y ETAPA 3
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
        tk = normalizar_ticker(row.get("MONEDA"))
        if not tk:
            continue
        etapa = str(row.get("ETAPA") or "VERDE").strip().upper()
        blind = a_float(row.get("BLINDAJE %"), 75.0)
        if blind <= 1.0:
            blind = round(blind * 100.0, 1)
        monedas_e1[tk] = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "etapa": etapa,
            "blindaje_pct": blind,
            "precio_inicio": a_float(row.get("PRECIO INICIO"), 0.0),
            "estructura_1d": str(row.get("ESTRUCTURA 1D") or "Suelo / Base 1d").strip(),
            "ventana": str(row.get("VENTANA SIMILITUD") or "0-2 días").strip(),
            "accion_e1": str(row.get("ACCIÓN MATRIZ") or "").strip(),
            "dictamen_e1": str(row.get("DICTAMEN ASISTENTE IA") or "").strip(),
            "en_radar_activo": True
        }

    for row in registro_maestro:
        tk = normalizar_ticker(row.get("Moneda"))
        if not tk:
            continue
        cat = str(row.get("Catalogación") or "VERDE").strip().upper()
        etapa = "ROJO" if "ROJ" in cat else ("AMARILLO" if "AMARILL" in cat else "VERDE")
        if tk not in monedas_e1:
            monedas_e1[tk] = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "etapa": etapa,
                "blindaje_pct": 85.0 if etapa == "ROJO" else 70.0,
                "precio_inicio": a_float(row.get("Precio Inicial ($)"), 0.0),
                "estructura_1d": str(row.get("Estructura 1D") or "Suelo / Base 1d").strip(),
                "ventana": str(row.get("Ventana Tiempo Subida (Similitud)") or "0-2 días").strip(),
                "accion_e1": str(row.get("Entrega a Pre-Explosión (Ley 1)") or "").strip(),
                "dictamen_e1": str(row.get("Motivo / Diagnóstico 6 Leyes") or "").strip(),
                "en_radar_activo": False
            }

    for clave_p in ("graduadas_pre_explosion", "activas", "posta"):
        bloque = perlas.get(clave_p)
        if not isinstance(bloque, dict):
            continue
        for k, info in bloque.items():
            if not isinstance(info, dict):
                continue
            tk = normalizar_ticker(info.get("base") or info.get("symbol") or k)
            if not tk:
                continue
            et_raw = str(info.get("etapa") or info.get("fase") or "VERDE").upper()
            et = "ROJO" if "ROJ" in et_raw else ("AMARILLO" if "AMARILL" in et_raw else "VERDE")
            blind = a_float(info.get("blindaje_pct") or info.get("prob_conv_est"), 75.0)
            if blind <= 1.0:
                blind = round(blind * 100.0, 1)
            if tk not in monedas_e1:
                monedas_e1[tk] = {
                    "ticker": tk,
                    "symbol": f"{tk}USDT",
                    "etapa": et,
                    "blindaje_pct": blind,
                    "precio_inicio": a_float(info.get("precio_entrada") or info.get("precio_inicial"), 0.0),
                    "estructura_1d": str(info.get("estructura_1d") or "Suelo / Base 1d"),
                    "ventana": str(info.get("ventana_tiempo_est") or "0-2 días"),
                    "accion_e1": "PRIORIDAD_ETAPA_2",
                    "dictamen_e1": str(info.get("motivo") or ""),
                    "en_radar_activo": True
                }

    for lista_k in ("prioridad_etapa2", "seguimiento_semanal"):
        for it in rep_ia.get(lista_k) or []:
            if not isinstance(it, dict):
                continue
            tk = normalizar_ticker(it.get("base") or it.get("symbol"))
            if not tk:
                continue
            et_raw = str(it.get("etapa") or "ROJO").upper()
            et = "ROJO" if "ROJ" in et_raw else ("AMARILLO" if "AMARILL" in et_raw else "VERDE")
            blind = a_float(it.get("blindaje_pct"), 85.0)
            if blind <= 1.0:
                blind = round(blind * 100.0, 1)
            if tk not in monedas_e1:
                monedas_e1[tk] = {
                    "ticker": tk,
                    "symbol": f"{tk}USDT",
                    "etapa": et,
                    "blindaje_pct": blind,
                    "precio_inicio": a_float(it.get("precio_entrada"), 0.0),
                    "estructura_1d": str(it.get("estructura_1d") or "Suelo / Base 1d"),
                    "ventana": str(it.get("ventana_tiempo_est") or "0-2 días"),
                    "accion_e1": "PRIORIDAD_ETAPA_2",
                    "dictamen_e1": str(it.get("dictamen") or ""),
                    "en_radar_activo": True
                }

    return {
        "ok": bool(monedas_e1),
        "ruta_excel": ruta_xl,
        "monedas": monedas_e1,
        "diagnostico_ia": str(rep_ia.get("diagnostico_global") or rep_ia.get("resumen_ia") or "").strip(),
        "total_activas": len([m for m in monedas_e1.values() if m.get("en_radar_activo")]),
        "total_historico": len(monedas_e1)
    }


def cargar_etapa_2() -> dict:
    ruta_xl = buscar_archivo(EXCEL_ETAPA_2)
    wb = openpyxl.load_workbook(ruta_xl, data_only=True) if ruta_xl else None

    hoja_contrato = leer_hoja_excel(wb, "0_TOP_OPERATIVO_MATRIZ")
    hoja_resumen = leer_hoja_excel(wb, "7_RESUMEN_VER_AMA_ROJ")
    hoja_checklist = leer_hoja_excel(wb, "7_CHECKLIST_POTENCIAL")
    hoja_corte = leer_hoja_excel(wb, "8_CORTE_NUEVO_CRUZADO")
    rep_e2 = cargar_json(JSON_ETAPA_2_IA)

    top_10_potencial = []
    top_5_operar = []

    # 1. Prioridad máxima: JSON contrato directo de Etapa 2
    if isinstance(rep_e2, dict) and rep_e2.get("top_10_potencial"):
        for it in rep_e2.get("top_10_potencial") or []:
            tk = normalizar_ticker(it.get("ticker") or it.get("symbol"))
            if not tk:
                continue
            item = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "rank_top10": int(a_float(it.get("rank_top10"), len(top_10_potencial) + 1)),
                "rank_top5": int(a_float(it.get("rank_top5"), 0)),
                "etapa_e1": str(it.get("color_actual") or "ROJO").upper(),
                "estado_embudo": str(it.get("estado_embudo") or ""),
                "accion_matriz": str(it.get("accion_matriz_e2") or "VIGILAR_COMPRESION"),
                "potencial_99": a_float(it.get("score_potencial_99"), 80.0),
                "prob_rojo_pct": int(a_float(it.get("prob_rojo_pct"), 75)),
                "blindaje_e1": a_float(it.get("blindaje_e1"), 80.0),
                "precio_entrada": a_float(it.get("precio_entrada_sug") or it.get("precio_actual"), 0.0),
                "stop_loss": a_float(it.get("stop_loss_sug"), 0.0),
                "tp1": a_float(it.get("tp1_sug"), 0.0),
                "var_24h": a_float(it.get("subida_24h_dia_pct"), 0.0),
                "rsi_1h": a_float(it.get("rsi_1h"), 50.0),
                "vol_surge": a_float(it.get("vol_surge"), 1.0),
                "ob_ratio": a_float(it.get("ob_ratio_e1"), 1.15),
                "estructura_1d": str(it.get("estructura_1d") or "Suelo / Base 1d"),
                "ventana": str(it.get("ventana_tiempo_est") or "0-2 días")
            }
            top_10_potencial.append(item)
            if item["rank_top5"] > 0 or item["accion_matriz"] == "EJECUTAR_COMPRA_INMEDIATA":
                top_5_operar.append(item)

    # 2. Si no estuvo en JSON, leer directamente de la pestaña contrato 0_TOP_OPERATIVO_MATRIZ del Excel
    if not top_10_potencial and hoja_contrato:
        for row in hoja_contrato:
            tk = normalizar_ticker(row.get("Moneda"))
            if not tk:
                continue
            rk5_raw = str(row.get("Rank Top 5") or "").strip()
            rk5 = int(a_float(rk5_raw, 0)) if rk5_raw.isdigit() else 0
            accion = str(row.get("Acción Matriz") or "").strip()
            v24 = a_float(row.get("Var 24h (%)"), 0.0)
            if abs(v24) < 1.0 and v24 != 0.0:
                v24 = round(v24 * 100.0, 2)
            item = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "rank_top10": int(a_float(row.get("Rank Top 10"), len(top_10_potencial) + 1)),
                "rank_top5": rk5,
                "etapa_e1": str(row.get("Etapa E1") or "ROJO").upper(),
                "estado_embudo": str(row.get("Estado Embudo") or ""),
                "accion_matriz": accion or ("EJECUTAR_COMPRA_INMEDIATA" if rk5 > 0 else "VIGILAR_COMPRESION"),
                "potencial_99": a_float(row.get("Potencial (%)"), 80.0),
                "prob_rojo_pct": int(a_float(row.get("Prob. Rojo (%)"), 75)),
                "blindaje_e1": a_float(row.get("Blindaje E1 (%)"), 80.0),
                "precio_entrada": a_float(row.get("Precio Entrada ($)"), 0.0),
                "stop_loss": a_float(row.get("Stop Sugerido (-3.5%)"), 0.0),
                "tp1": a_float(row.get("TP1 Sugerido (+8%)"), 0.0),
                "var_24h": v24,
                "rsi_1h": a_float(row.get("RSI 1h"), 50.0),
                "vol_surge": a_float(row.get("Vol Surge"), 1.0),
                "ob_ratio": a_float(row.get("OB Ratio"), 1.15),
                "estructura_1d": str(row.get("Estructura 1D") or "Suelo / Base 1d"),
                "ventana": str(row.get("Ventana Similitud") or "0-2 días")
            }
            top_10_potencial.append(item)
            if rk5 > 0 or accion == "EJECUTAR_COMPRA_INMEDIATA":
                top_5_operar.append(item)

    # 3. Fallback secundario si aún se usa Excel viejo de Pre-Explosión (7_RESUMEN_VER_AMA_ROJ)
    if not top_10_potencial and hoja_resumen:
        for idx, row in enumerate(hoja_resumen, 1):
            tk = normalizar_ticker(row.get("Moneda"))
            if not tk:
                continue
            bloque = str(row.get("Bloque") or "").upper()
            p_act = a_float(row.get("Precio Actual ($)"), 0.0)
            sc = int(a_float(row.get("Score / Prob. (%)"), 70))
            es_roja = "ROJO" in bloque
            item = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "rank_top10": idx,
                "rank_top5": len(top_5_operar) + 1 if (es_roja and len(top_5_operar) < 5) else 0,
                "etapa_e1": "ROJO" if es_roja else ("AMARILLO" if "AMARILLO" in bloque else "VERDE"),
                "estado_embudo": "🔥 TOP 5 OPERAR" if es_roja else "👁️ VIGILAR",
                "accion_matriz": "EJECUTAR_COMPRA_INMEDIATA" if es_roja else "VIGILAR_COMPRESION",
                "potencial_99": float(sc),
                "prob_rojo_pct": sc,
                "blindaje_e1": float(sc),
                "precio_entrada": p_act,
                "stop_loss": round(p_act * 0.965, 8) if p_act > 0 else 0.0,
                "tp1": round(p_act * 1.08, 8) if p_act > 0 else 0.0,
                "var_24h": a_float(row.get("Var 24h (%)"), 0.0) * 100.0,
                "rsi_1h": 50.0,
                "vol_surge": 1.2,
                "ob_ratio": 1.15,
                "estructura_1d": "Suelo / Base 1d",
                "ventana": "0-2 días"
            }
            if len(top_10_potencial) < 10:
                top_10_potencial.append(item)
            if item["rank_top5"] > 0:
                top_5_operar.append(item)

    top_5_operar.sort(key=lambda x: (x["rank_top5"] if x["rank_top5"] > 0 else 99, -x["potencial_99"]))
    top_10_potencial.sort(key=lambda x: (x["rank_top10"], -x["potencial_99"]))

    universe_e2 = set()
    for row in hoja_corte:
        tk = normalizar_ticker(row.get("Ticker"))
        if tk:
            universe_e2.add(tk)
    for row in hoja_checklist:
        tk = normalizar_ticker(row.get("Moneda"))
        if tk:
            universe_e2.add(tk)
    for it in top_10_potencial:
        universe_e2.add(it["ticker"])

    return {
        "ok": bool(top_10_potencial or universe_e2),
        "ruta_excel": ruta_xl,
        "top_10_potencial": top_10_potencial[:10],
        "top_5_operar": top_5_operar[:5],
        "universo_e2": universe_e2,
        "diagnostico_ia": str(rep_e2.get("diagnostico_ia") or "").strip(),
        "perdedoras_caida_libre": set(rep_e2.get("perdedoras_caida_libre") or []),
        "perdedoras_piso_rebote": list(rep_e2.get("perdedoras_piso_rebote") or [])
    }


def cargar_etapa_3() -> dict:
    ruta_xl = buscar_archivo(EXCEL_ETAPA_3)
    wb = openpyxl.load_workbook(ruta_xl, data_only=True) if ruta_xl else None

    hoja_ia = leer_hoja_excel(wb, "ASISTENTE_IA_GANADORAS")
    hoja_cruce = leer_hoja_excel(wb, "CRUCE_Y_PATRONES")
    hoja_params = leer_hoja_excel(wb, "PARAMETROS_RADAR")
    rep_g = cargar_json(JSON_ETAPA_3_IA)

    bonus_map = {}
    segunda_ola = []
    reincidentes = []

    for it in rep_g.get("ranking_asistente_ia") or []:
        tk = normalizar_ticker(it.get("ticker") or it.get("symbol"))
        if not tk:
            continue
        bonus_map[tk] = {
            "ticker": tk,
            "bonus_matriz": int(a_float(it.get("bonus_matriz"), 0)),
            "veces_mes": int(a_float(it.get("veces_mes"), 0)),
            "veces_semana": int(a_float(it.get("veces_semana"), 0)),
            "estado_tactico": str(it.get("estado_tactico") or ""),
            "segunda_ola": bool(it.get("segunda_ola")),
            "nota_ia": str(it.get("nota_ia") or "")
        }
        if it.get("segunda_ola"):
            segunda_ola.append(bonus_map[tk])
        if it.get("es_reincidente_efectiva"):
            reincidentes.append(bonus_map[tk])

    if not bonus_map and hoja_ia:
        for row in hoja_ia:
            tk = normalizar_ticker(row.get("MONEDA"))
            if not tk:
                continue
            est_t = str(row.get("ESTADO TÁCTICO") or "")
            bonus_map[tk] = {
                "ticker": tk,
                "bonus_matriz": int(a_float(row.get("PUNTAJE MATRIZ"), 0)),
                "veces_mes": int(a_float(row.get("VECES MES"), 0)),
                "veces_semana": int(a_float(row.get("VECES SEM"), 0)),
                "estado_tactico": est_t,
                "segunda_ola": "SEGUNDA_OLA" in est_t,
                "nota_ia": str(row.get("DICTAMEN ASISTENTE IA") or "")
            }
            if "SEGUNDA_OLA" in est_t:
                segunda_ola.append(bonus_map[tk])

    cruce_map = {}
    for row in hoja_cruce:
        tk = normalizar_ticker(row.get("MONEDA"))
        if not tk:
            continue
        cruce_map[tk] = {
            "moneda": tk,
            "veces_win": int(a_float(row.get("VECES WIN"), 1)),
            "en_radar": str(row.get("EN RADAR PRE-EXP") or "➖ NO"),
            "anticipacion": str(row.get("ANTICIPACIÓN") or "-"),
            "estado_lat": str(row.get("ESTADO ESTRUCTURA") or ""),
            "secuencia": str(row.get("SECUENCIA COLORES") or "")
        }

    stats_radar = rep_g.get("parametros_verde_ganadora") or {}
    if not stats_radar and hoja_params:
        for row in hoja_params:
            k = str(row.get("Parámetro Evaluado") or "")
            v = row.get("Valor Real")
            if "Aciertos Confirmados" in k:
                stats_radar["total_aciertos"] = int(a_float(v, 0))
            elif "Total Monedas Detectadas" in k:
                stats_radar["total_registradas"] = int(a_float(v, 0))

    return {
        "ok": bool(bonus_map or cruce_map or rep_g),
        "ruta_excel": ruta_xl,
        "bonus_map": bonus_map,
        "segunda_ola": segunda_ola[:5],
        "reincidentes": reincidentes[:8],
        "cruce_map": cruce_map,
        "stats_radar": stats_radar,
        "diagnostico_ia": str(rep_g.get("diagnostico_global") or "").strip()
    }


# ==============================================================================
# 3. CEREBRO DE ASIGNACIÓN: TOP 10 POTENCIAL -> TOP 5 ÓRDENES + AUTOPSIA
# ==============================================================================
def ensamblar_decision_central(e1: dict, e2: dict, e3: dict, mapa_vivo: dict, ganadoras_hoy: list) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")

    top_10 = list(e2.get("top_10_potencial") or [])
    top_5 = list(e2.get("top_5_operar") or [])
    caida_libre_set = e2.get("perdedoras_caida_libre") or set()

    # Si Etapa 2 aún no generó Top 5 (ej. primera corrida aislada), rescatar desde Etapa 1 (ROJO de mayor blindaje)
    if not top_5 and e1.get("monedas"):
        candidatas_e1 = [
            m for m in e1["monedas"].values()
            if m.get("etapa") == "ROJO" and m["ticker"] not in caida_libre_set
        ]
        candidatas_e1.sort(key=lambda x: -x.get("blindaje_pct", 0))
        for idx, m in enumerate(candidatas_e1[:5], 1):
            tk = m["ticker"]
            vivo = mapa_vivo.get(tk, {})
            p_ent = float(vivo.get("precio") or m.get("precio_inicio") or 0.0)
            item_rescate = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "rank_top10": idx,
                "rank_top5": idx,
                "etapa_e1": "ROJO",
                "estado_embudo": f"🔥 TOP 5 OPERAR (#{idx}) • RESCATE E1",
                "accion_matriz": "EJECUTAR_COMPRA_INMEDIATA",
                "potencial_99": float(m.get("blindaje_pct") or 85.0),
                "prob_rojo_pct": int(m.get("blindaje_pct") or 85),
                "blindaje_e1": float(m.get("blindaje_pct") or 85.0),
                "precio_entrada": p_ent,
                "stop_loss": round(p_ent * 0.965, 8) if p_ent > 0 else 0.0,
                "tp1": round(p_ent * 1.08, 8) if p_ent > 0 else 0.0,
                "var_24h": float(vivo.get("cambio_24h") or 0.0),
                "rsi_1h": 52.0,
                "vol_surge": 1.25,
                "ob_ratio": 1.20,
                "estructura_1d": m.get("estructura_1d", "Suelo / Base 1d"),
                "ventana": m.get("ventana", "0-2 días")
            }
            top_5.append(item_rescate)
            if not any(x["ticker"] == tk for x in top_10):
                top_10.append(item_rescate)

    # Enriquecer Top 10 y Top 5 con precios en vivo y bonus de Etapa 3
    bonus_e3 = e3.get("bonus_map") or {}
    monedas_e1 = e1.get("monedas") or {}

    def _enriquecer_item(it: dict) -> dict:
        tk = it["ticker"]
        vivo = mapa_vivo.get(tk, {})
        b3 = bonus_e3.get(tk, {})
        m1 = monedas_e1.get(tk, {})

        p_vivo = float(vivo.get("precio") or it.get("precio_entrada") or 0.0)
        if p_vivo > 0:
            it["precio_entrada"] = p_vivo
            it["stop_loss"] = round(p_vivo * 0.965, 8)
            it["tp1"] = round(p_vivo * 1.08, 8)
            it["var_24h"] = float(vivo.get("cambio_24h", it.get("var_24h", 0.0)))

        bonus_g = int(b3.get("bonus_matriz") or 0)
        it["bonus_ganadoras"] = bonus_g
        it["es_segunda_ola"] = bool(b3.get("segunda_ola"))
        it["veces_ganadora_mes"] = int(b3.get("veces_mes") or 0)
        it["dictamen_e1"] = m1.get("dictamen_e1", "")
        it["nota_ganadoras"] = b3.get("nota_ia", "")
        it["score_final_matriz"] = round(min(99.9, float(it.get("potencial_99") or 80.0) + (bonus_g * 0.15)), 1)
        return it

    top_10 = [_enriquecer_item(dict(x)) for x in top_10[:10]]
    top_5 = [_enriquecer_item(dict(x)) for x in top_5[:5]]
    set_top5 = {x["ticker"] for x in top_5}

    # Asignación de Traders (1 a 5) a las Top 5 Rojas Comprimidas
    ordenes_traders = []
    for idx, it in enumerate(top_5):
        trader_nom = TRADERS_NOMBRES[idx] if idx < len(TRADERS_NOMBRES) else f"Trader {idx+1}"
        ordenes_traders.append({
            "orden_id": f"ORD-{fecha_hoy.replace('-', '')}-{idx+1:02d}",
            "trader": trader_nom,
            "ticker": it["ticker"],
            "symbol": it["symbol"],
            "etapa": it["etapa_e1"],
            "accion": "COMPRA_SPOT_ESCALONADA",
            "estado_orden": "LISTA_PARA_EJECUTAR",
            "precio_entrada": it["precio_entrada"],
            "stop_loss": it["stop_loss"],
            "tp1": it["tp1"],
            "score_matriz": it["score_final_matriz"],
            "blindaje_e1": it["blindaje_e1"],
            "prob_rojo_pct": it["prob_rojo_pct"],
            "var_24h": it["var_24h"],
            "rsi_1h": it["rsi_1h"],
            "vol_surge": it["vol_surge"],
            "estructura_1d": it["estructura_1d"],
            "ventana": it["ventana"],
            "motivo": (
                f"Top #{idx+1} Roja Comprimida (Pot {it['score_final_matriz']}% | Blindaje E1 {it['blindaje_e1']:.0f}% | "
                f"RSI1h {it['rsi_1h']:.0f} | Vol x{it['vol_surge']:.1f})"
            )
        })

    # Vigilancia para Asistente 1 (Puestos 6..10 del Top 10 Potencial) y Asistente 2 (Segunda Ola Etapa 3)
    vigilancia_asistente_1 = [x for x in top_10 if x["ticker"] not in set_top5]
    vigilancia_asistente_2 = []
    for so in e3.get("segunda_ola") or []:
        tk = so["ticker"]
        if tk in set_top5:
            continue
        vivo = mapa_vivo.get(tk, {})
        vigilancia_asistente_2.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "precio_actual": float(vivo.get("precio") or 0.0),
            "var_24h": float(vivo.get("cambio_24h") or 0.0),
            "veces_mes": so.get("veces_mes", 1),
            "bonus_matriz": so.get("bonus_matriz", 10),
            "nota": so.get("nota_ia") or "Ganadora recurrente en retroceso sano hacia soporte."
        })

    # Autopsia Retrospectiva: Ganadoras reales >= +10% hoy vs nuestro Radar E1/E2/Top10/Top5
    set_top10 = {x["ticker"] for x in top_10}
    set_e1 = set(monedas_e1.keys())
    set_e2 = set(e2.get("universo_e2") or set())

    autopsia_hoy = []
    capturadas_top10 = 0
    capturadas_radar = 0

    for g in ganadoras_hoy[:10]:
        tk = g["ticker"]
        if tk in set_top5:
            diag_cap = "✅ CAPTURADA EN TOP 5 OPERAR"
            capturadas_top10 += 1
            capturadas_radar += 1
        elif tk in set_top10:
            diag_cap = "👁️ EN TOP 10 POTENCIAL (99%)"
            capturadas_top10 += 1
            capturadas_radar += 1
        elif tk in set_e1 or tk in set_e2:
            diag_cap = "🟡 DETECTADA EN RADAR E1/E2"
            capturadas_radar += 1
        else:
            diag_cap = "⚪ EXPLOSIÓN ESPONTÁNEA (FUERA DE RADAR)"

        autopsia_hoy.append({
            "ticker": tk,
            "cambio_24h": g["cambio_24h"],
            "precio": g["precio"],
            "vol_m": round(g["vol_usdt"] / 1_000_000, 2),
            "cobertura_sistema": diag_cap
        })

    # Síntesis ejecutiva IA para el Jefe
    resumen_jefe = (
        f"Corte {ts_art}: {len(ordenes_traders)} órdenes listas (Top 5 Rojas Comprimidas) asignadas a Traders, "
        f"{len(vigilancia_asistente_1)} candidatas en Top 10 bajo vigilancia de Asistente 1 y "
        f"{len(vigilancia_asistente_2)} setups de Segunda Ola en Asistente 2. "
        f"Cobertura sobre ganadoras >=+10% hoy: {capturadas_radar}/{len(autopsia_hoy)} en radar."
    )

    if GEMINI_API_KEY and genai is not None and ordenes_traders:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            prompt = (
                "Sos el Director de Operaciones de Matriz Central Cripto (Binance Spot). "
                "En máximo 2 líneas ejecutivas para el Jefe, resumí la calidad del Top 5 listo para operar hoy:\n"
                + "\n".join([
                    f"- {o['ticker']}: Entrada {formatear_precio(o['precio_entrada'])}, Pot {o['score_matriz']}%, Var24h {o['var_24h']:+.1f}%, {o['estructura_1d']}"
                    for o in ordenes_traders
                ])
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
        "version": "V4.0",
        "actualizado_art": ts_art,
        "fecha": fecha_hoy,
        "resumen_jefe": resumen_jefe,
        "ordenes_listas_count": len(ordenes_traders),
        "ordenes_traders": ordenes_traders,
        "top_5_operar": top_5,
        "top_10_potencial": top_10,
        "vigilancia_asistente_1": vigilancia_asistente_1,
        "vigilancia_asistente_2": vigilancia_asistente_2,
        "autopsia_hoy": autopsia_hoy,
        "metricas_cobertura": {
            "ganadoras_10pct_hoy": len(autopsia_hoy),
            "en_top10_hoy": capturadas_top10,
            "en_radar_e1_e2_hoy": capturadas_radar,
            "universo_e1": e1.get("total_historico", 0),
            "activas_e1": e1.get("total_activas", 0),
            "aciertos_historicos_radar": e3.get("stats_radar", {}).get("total_aciertos", 0)
        },
        "fuentes_conectadas": {
            "etapa_1_ok": e1.get("ok", False),
            "etapa_2_ok": e2.get("ok", False),
            "etapa_3_ok": e3.get("ok", False)
        }
    }


# ==============================================================================
# 4. EXPORTACIÓN DE EXCEL MAESTRO Y JSONS PARA GESTOR SEMANAL / WEB
# ==============================================================================
def generar_excel_matriz_maestra(decision: dict) -> str:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    fill_dark = PatternFill("solid", fgColor="0F172A")
    fill_sub = PatternFill("solid", fgColor="1E293B")
    fill_gold = PatternFill("solid", fgColor="FEF3C7")
    fill_green = PatternFill("solid", fgColor="DCFCE7")
    fill_red = PatternFill("solid", fgColor="FEE2E2")
    fill_blue = PatternFill("solid", fgColor="E0F2FE")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")

    font_title = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    font_sub = Font(name="Arial", size=10, bold=True, color="0F172A")
    font_hdr = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
    font_body = Font(name="Arial", size=9.5, color="0F172A")
    font_bold = Font(name="Arial", size=9.5, bold=True, color="0F172A")

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --------------------------------------------------------------------------
    # HOJA 0: TABLERO EJECUTIVO + AUTOPSIA RETROSPECTIVA
    # --------------------------------------------------------------------------
    ws0 = wb.create_sheet("0_TABLERO_EJECUTIVO")
    ws0.views.sheetView[0].showGridLines = True
    ws0.merge_cells("A1:F1")
    ws0["A1"] = f"MATRIZ CENTRAL MAESTRA • TABLERO EJECUTIVO Y AUTOPSIA ({decision['actualizado_art']})"
    ws0["A1"].fill, ws0["A1"].font = fill_dark, font_title
    ws0.row_dimensions[1].height = 28

    ws0.merge_cells("A2:F2")
    ws0["A2"] = f"Dictamen Jefe: {decision['resumen_jefe']}"
    ws0["A2"].fill, ws0["A2"].font = fill_gold, font_sub
    ws0["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws0.row_dimensions[2].height = 34

    met = decision.get("metricas_cobertura", {})
    fuentes = decision.get("fuentes_conectadas", {})
    kpis = [
        ("Indicador Central", "Valor Actual", "Estado Operativo"),
        ("Órdenes IA Listas (Top 5 Rojas Comprimidas)", decision["ordenes_listas_count"], "Asignadas a Traders 1-5"),
        ("Candidatas en Top 10 Potencial (99%)", len(decision["top_10_potencial"]), "5 en ejecución + 5 en vigilancia Asistente 1"),
        ("Oportunidades Segunda Ola (Etapa 3)", len(decision["vigilancia_asistente_2"]), "Asignadas a Asistente 2"),
        ("Monedas Activas Cazador Táctico (E1)", met.get("activas_e1", 0), f"Universo histórico E1: {met.get('universo_e1', 0)}"),
        ("Cobertura Ganadoras >=+10% Hoy", f"{met.get('en_radar_e1_e2_hoy', 0)} / {met.get('ganadoras_10pct_hoy', 0)}", f"En Top 10: {met.get('en_top10_hoy', 0)}"),
        ("Conexión Fuentes (E1 / E2 / E3)", f"{'OK' if fuentes.get('etapa_1_ok') else 'OFF'} / {'OK' if fuentes.get('etapa_2_ok') else 'OFF'} / {'OK' if fuentes.get('etapa_3_ok') else 'OFF'}", "Lectura directa de Excel + JSON")
    ]
    for r_i, (k, v, d) in enumerate(kpis, start=4):
        c1, c2, c3 = ws0.cell(r_i, 1, k), ws0.cell(r_i, 2, v), ws0.cell(r_i, 3, d)
        for c in (c1, c2, c3):
            c.border = border
            c.font = font_hdr if r_i == 4 else (font_bold if r_i == 5 else font_body)
            if r_i == 4:
                c.fill = fill_sub
            elif r_i == 5:
                c.fill = fill_green

    # Tabla Autopsia Retrospectiva a partir de fila 13
    ws0.merge_cells("A13:F13")
    ws0["A13"] = "AUTOPSIA RETROSPECTIVA DEL DÍA • GANADORAS REALES BINANCE (>= +10%) VS NUESTRO RADAR"
    ws0["A13"].fill, ws0["A13"].font = fill_sub, font_hdr
    ws0.row_dimensions[13].height = 22

    hdrs_aut = ["Rank", "Moneda", "Subida 24h %", "Precio Actual ($)", "Volumen 24h ($M)", "Cobertura en Nuestro Sistema"]
    for ci, h in enumerate(hdrs_aut, 1):
        c = ws0.cell(14, ci, h)
        c.fill, c.font, c.border = fill_dark, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, au in enumerate(decision.get("autopsia_hoy", []), start=15):
        ws0.cell(idx, 1, idx - 14)
        ws0.cell(idx, 2, au["ticker"])
        c_g = ws0.cell(idx, 3, round(au["cambio_24h"] / 100.0, 4))
        c_p = ws0.cell(idx, 4, au["precio"])
        ws0.cell(idx, 5, au["vol_m"])
        ws0.cell(idx, 6, au["cobertura_sistema"])
        c_g.number_format = "+0.00%"
        c_p.number_format = "$#,##0.00000"
        row_fl = fill_green if "✅" in au["cobertura_sistema"] or "👁️" in au["cobertura_sistema"] else (fill_blue if "🟡" in au["cobertura_sistema"] else fill_zebra)
        for ci in range(1, 7):
            cell = ws0.cell(idx, ci)
            cell.fill = row_fl
            cell.font = font_bold if ci in (2, 6) else font_body
            cell.border = border

    for ci, w in enumerate([36, 18, 22, 18, 18, 42], 1):
        ws0.column_dimensions[get_column_letter(ci)].width = w

    # --------------------------------------------------------------------------
    # HOJA 1: MESA DE TRADERS (TOP 5 ROJAS COMPRIMIDAS LISTAS PARA OPERAR)
    # --------------------------------------------------------------------------
    ws1 = wb.create_sheet("1_ORDENES_TRADERS_TOP5")
    ws1.views.sheetView[0].showGridLines = True
    hdrs_tr = [
        "ID Orden", "Trader Asignado", "Moneda", "Etapa", "Estado",
        "Precio Entrada ($)", "Stop Loss (-3.5%)", "TP1 (+8.0%)",
        "Score Matriz %", "Blindaje E1 %", "Var 24h %", "RSI 1h", "Vol Surge",
        "Estructura 1D", "Ventana", "Motivo Técnico"
    ]
    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(hdrs_tr))
    ws1["A1"] = f"MESA DE TRADERS • TOP 5 ROJAS COMPRIMIDAS LISTAS PARA EJECUTAR ({decision['actualizado_art']})"
    ws1["A1"].fill, ws1["A1"].font = fill_dark, font_title
    ws1.row_dimensions[1].height = 28

    for ci, h in enumerate(hdrs_tr, 1):
        c = ws1.cell(3, ci, h)
        c.fill, c.font, c.border = fill_sub, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, o in enumerate(decision.get("ordenes_traders", []), start=4):
        ws1.row_dimensions[idx].height = 22
        ws1.cell(idx, 1, o["orden_id"])
        ws1.cell(idx, 2, o["trader"])
        ws1.cell(idx, 3, o["ticker"])
        ws1.cell(idx, 4, o["etapa"])
        ws1.cell(idx, 5, o["estado_orden"])
        c_e = ws1.cell(idx, 6, o["precio_entrada"])
        c_s = ws1.cell(idx, 7, o["stop_loss"])
        c_t = ws1.cell(idx, 8, o["tp1"])
        ws1.cell(idx, 9, o["score_matriz"])
        ws1.cell(idx, 10, o["blindaje_e1"])
        c_v = ws1.cell(idx, 11, round(o["var_24h"] / 100.0, 4))
        ws1.cell(idx, 12, o["rsi_1h"])
        ws1.cell(idx, 13, o["vol_surge"])
        ws1.cell(idx, 14, o["estructura_1d"])
        ws1.cell(idx, 15, o["ventana"])
        ws1.cell(idx, 16, o["motivo"])

        c_e.number_format = "$#,##0.00000"
        c_s.number_format = "$#,##0.00000"
        c_t.number_format = "$#,##0.00000"
        c_v.number_format = "+0.00%;-0.00%;0.00%"
        for ci in range(1, len(hdrs_tr) + 1):
            cell = ws1.cell(idx, ci)
            cell.fill = fill_red if ci in (3, 4, 5) else fill_green
            cell.font = font_bold if ci in (2, 3, 5, 6, 9) else font_body
            cell.border = border

    for ci in range(1, len(hdrs_tr) + 1):
        ws1.column_dimensions[get_column_letter(ci)].width = 48 if ci == 16 else (22 if ci in (2, 5, 14) else 15)

    # --------------------------------------------------------------------------
    # HOJA 2: TOP 10 POTENCIAL (99%) Y VIGILANCIA DE ASISTENTES
    # --------------------------------------------------------------------------
    ws2 = wb.create_sheet("2_TOP10_POTENCIAL_ASISTENTES")
    ws2.views.sheetView[0].showGridLines = True
    hdrs_t10 = [
        "Rank Top 10", "Asignación", "Moneda", "Etapa E1", "Score Matriz %",
        "Prob. Rojo %", "Blindaje E1 %", "Bonus E3", "Precio Actual ($)",
        "Var 24h %", "Estructura 1D", "Estado Embudo"
    ]
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(hdrs_t10))
    ws2["A1"] = "EMBUDO COMPLETO • TOP 10 POTENCIAL (99%) -> ASIGNACIÓN TRADERS & ASISTENTES"
    ws2["A1"].fill, ws2["A1"].font = fill_dark, font_title
    ws2.row_dimensions[1].height = 28

    for ci, h in enumerate(hdrs_t10, 1):
        c = ws2.cell(3, ci, h)
        c.fill, c.font, c.border = fill_sub, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, it in enumerate(decision.get("top_10_potencial", []), start=4):
        es_t5 = int(it.get("rank_top5") or 0) > 0
        asig = f"🔥 TRADER #{it['rank_top5']}" if es_t5 else "👁️ ASISTENTE 1 (VIGILAR)"
        ws2.cell(idx, 1, it.get("rank_top10", idx - 3))
        ws2.cell(idx, 2, asig)
        ws2.cell(idx, 3, it["ticker"])
        ws2.cell(idx, 4, it["etapa_e1"])
        ws2.cell(idx, 5, it["score_final_matriz"])
        ws2.cell(idx, 6, it["prob_rojo_pct"])
        ws2.cell(idx, 7, it["blindaje_e1"])
        ws2.cell(idx, 8, it.get("bonus_ganadoras", 0))
        c_p = ws2.cell(idx, 9, it["precio_entrada"])
        c_v = ws2.cell(idx, 10, round(it["var_24h"] / 100.0, 4))
        ws2.cell(idx, 11, it["estructura_1d"])
        ws2.cell(idx, 12, it["estado_embudo"])
        c_p.number_format = "$#,##0.00000"
        c_v.number_format = "+0.00%;-0.00%;0.00%"
        for ci in range(1, len(hdrs_t10) + 1):
            cell = ws2.cell(idx, ci)
            cell.fill = fill_red if es_t5 else fill_gold
            cell.font = font_bold if ci in (2, 3, 5) else font_body
            cell.border = border

    for ci in range(1, len(hdrs_t10) + 1):
        ws2.column_dimensions[get_column_letter(ci)].width = 34 if ci in (2, 12) else (20 if ci == 11 else 14)

    wb.save(EXCEL_MATRIZ_MAESTRA)
    return EXCEL_MATRIZ_MAESTRA


# ==============================================================================
# 5. TELEGRAM (REPORTE EJECUTIVO + ÓRDENES TRADERS + EXCEL MAESTRO)
# ==============================================================================
def enviar_telegram_texto(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not texto:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True
    }
    if tid:
        payload["message_thread_id"] = tid
    try:
        res = requests.post(url, json=payload, timeout=20).json()
        if not res.get("ok") and "thread not found" in str(res.get("description", "")).lower():
            payload.pop("message_thread_id", None)
            requests.post(url, json=payload, timeout=20)
    except Exception as e:
        print(f"⚠️ Error enviando mensaje Telegram Matriz Central: {e}")


def enviar_telegram_documento(ruta: str, caption: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(ruta):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    data = {
        "chat_id": TELEGRAM_CHAT_ID,
        "caption": caption[:1020],
        "parse_mode": "HTML"
    }
    if tid:
        data["message_thread_id"] = tid
    try:
        with open(ruta, "rb") as doc:
            res = requests.post(url, data=data, files={"document": doc}, timeout=30).json()
            if not res.get("ok") and "thread not found" in str(res.get("description", "")).lower():
                data.pop("message_thread_id", None)
                doc.seek(0)
                requests.post(url, data=data, files={"document": doc}, timeout=30)
    except Exception as e:
        print(f"⚠️ Error enviando Excel Matriz Central: {e}")


def publicar_reporte_central(decision: dict, ruta_excel: str) -> None:
    ts = decision["actualizado_art"]
    ordenes = decision.get("ordenes_traders", [])
    vig_a1 = decision.get("vigilancia_asistente_1", [])
    vig_a2 = decision.get("vigilancia_asistente_2", [])
    met = decision.get("metricas_cobertura", {})

    msg = (
        f"🧠 <b>MATRIZ CENTRAL MAESTRA • CEREBRO OPERATIVO</b>\n"
        f"📅 <code>{ts}</code>\n"
        f"🎯 <b>Órdenes IA listas (Top 5 Rojas Comprimidas): {len(ordenes)}</b>\n\n"
        f"👔 <b>DICTAMEN JEFE:</b>\n<i>{html.escape(decision['resumen_jefe'])}</i>\n\n"
    )

    if ordenes:
        msg += "🔥 <b>MESA DE TRADERS • TOP 5 LISTAS PARA OPERAR:</b>\n"
        for idx, o in enumerate(ordenes, 1):
            tk = html.escape(o["ticker"])
            u_tr = f"https://www.binance.com/es/trade/{tk}_USDT"
            msg += (
                f"{idx}. <b>{tk}</b> ({html.escape(o['trader'])}) | Pot: <b>{o['score_matriz']}%</b>\n"
                f"   └ Entrada: <code>{formatear_precio(o['precio_entrada'])}</code> | "
                f"SL: <code>{formatear_precio(o['stop_loss'])}</code> | "
                f"TP1: <code>{formatear_precio(o['tp1'])}</code> • <a href=\"{u_tr}\">Spot</a>\n"
            )
    else:
        msg += "⏳ <i>Sin órdenes ejecutables en este corte.</i>\n"

    if vig_a1:
        tks_a1 = ", ".join(f"{x['ticker']} ({x['score_final_matriz']}%)" for x in vig_a1[:5])
        msg += f"\n👁️ <b>ASISTENTE 1 (Top 6-10 Potencial en Gatillo):</b>\n<code>{html.escape(tks_a1)}</code>\n"

    if vig_a2:
        tks_a2 = ", ".join(f"{x['ticker']} ({x['veces_mes']}x mes)" for x in vig_a2[:4])
        msg += f"\n🔄 <b>ASISTENTE 2 (Segunda Ola Ganadoras):</b>\n<code>{html.escape(tks_a2)}</code>\n"

    msg += (
        f"\n📐 <b>Autopsia Hoy:</b> {met.get('en_radar_e1_e2_hoy', 0)}/{met.get('ganadoras_10pct_hoy', 0)} "
        f"ganadoras &gt;=+10% detectadas previamente en radar."
    )

    enviar_telegram_texto(msg)
    enviar_telegram_documento(
        ruta_excel,
        f"📊 <b>{html.escape(EXCEL_MATRIZ_MAESTRA)}</b> • Órdenes IA listas: <b>{len(ordenes)}</b> ({ts})."
    )


# ==============================================================================
# 6. EJECUCIÓN PRINCIPAL
# ==============================================================================
def main():
    inicio = ahora_art()
    print(f"🧠 EJECUTANDO BOT MATRIZ CENTRAL V4.0 - {inicio.strftime('%Y-%m-%d %H:%M:%S')} ART")

    mapa_vivo, ganadoras_hoy = obtener_mercado_vivo()
    e1 = cargar_etapa_1()
    e2 = cargar_etapa_2()
    e3 = cargar_etapa_3()

    print(
        f"📡 Fuentes leídas -> E1: {e1['total_historico']} ({e1['total_activas']} activas) | "
        f"E2 Top10: {len(e2['top_10_potencial'])} / Top5: {len(e2['top_5_operar'])} | "
        f"E3 Bonus: {len(e3['bonus_map'])}"
    )

    decision = ensamblar_decision_central(e1, e2, e3, mapa_vivo, ganadoras_hoy)
    print(f"✅ Órdenes IA listas: {decision['ordenes_listas_count']} -> {[o['ticker'] for o in decision['ordenes_traders']]}")

    try:
        with open(JSON_CEREBRO_CENTRAL, "w", encoding="utf-8") as f:
            json.dump(decision, f, ensure_ascii=False, indent=2)
        with open(JSON_ESTADO_CENTRAL, "w", encoding="utf-8") as f:
            json.dump({
                "actualizado_art": decision["actualizado_art"],
                "ordenes_listas_count": decision["ordenes_listas_count"],
                "top_5_operar": [x["ticker"] for x in decision["top_5_operar"]],
                "top_10_potencial": [x["ticker"] for x in decision["top_10_potencial"]],
                "resumen_jefe": decision["resumen_jefe"]
            }, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando JSONs de Matriz Central: {e}")

    ruta_excel = generar_excel_matriz_maestra(decision)
    publicar_reporte_central(decision, ruta_excel)
    print("🏁 Cadena Matriz Central V4.0 completada con éxito.")


if __name__ == "__main__":
    main()
