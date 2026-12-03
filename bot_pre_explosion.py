#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bot_pre_explosion.py — ETAPA 2 CONECTADA A CAZADOR TÁCTICO + EMBUDO TOP 10 -> TOP 5 PARA MATRIZ CENTRAL
- Lee directamente HISTORICO_CAZADOR_TACTICO.xlsx (2_RADAR_ACTIVO_IA y 3_REGISTRO_MAESTRO),
  además de historial_perlas.json (activas/posta/graduadas) y reporte_ia_tactico.json.
- Genera la pestaña contrato '0_TOP_OPERATIVO_MATRIZ' con:
    1) TOP 10 POTENCIAL (99%): las 10 mejores candidatas rankeadas.
    2) TOP 5 ROJAS COMPRIMIDAS: las 5 mejores listas para operar con Entrada, Stop (-3.5%) y TP1 (+8%).
- Exporta 'reporte_ia_pre_explosion.json' y 'AUDITORIA_PRE_EXPLOSION.xlsx' sin perder hojas históricas.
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
EXCEL_PRE_FILE = "AUDITORIA_PRE_EXPLOSION.xlsx"

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]

UMBRAL_GANADORA_PCT = 8.0
UMBRAL_STOP_INVALIDACION_PCT = -7.0
VENTANA_MADURACION_DIAS = 20

# Umbrales base de Checklist en 3 niveles (editables también en fila 4 de 7_CHECKLIST_POTENCIAL)
CHECKLIST_MIN_APARICIONES = 6
CHECKLIST_MIN_PROB_REBOTE = 0.60
CHECKLIST_EXIGIR_ESCALO = "SÍ"
CHECKLIST_EXIGIR_NO_AGOTADA = "SÍ"

# Topes anti-FOMO y liquidez por bloque
MAX_SUBIDA_VERDE_BLOQUE_VERDE = 6.5
MAX_SUBIDA_24H_BLOQUE_VERDE = 9.0
MAX_SUBIDA_VERDE_BLOQUE_AMARILLO = 7.0
MAX_SUBIDA_24H_BLOQUE_AMARILLO = 10.0
MAX_SUBIDA_VERDE_BLOQUE_ROJO = 7.8
MAX_SUBIDA_24H_BLOQUE_ROJO = 14.0
MIN_VAR_24H_OPERABLE = -4.5
MIN_VOLUMEN_24H_MILLONES = 0.50
MAX_SOLAPAMIENTO_AMARILLO_ROJO = 2

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "BUSD", "AEUR", "EURI",
    "USD1", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "PAXG", "XAUT", "U", "USDG",
    "USDS", "PYUSD", "GUSD", "SUSD", "FRAX", "CREAM", "EPX", "FOR", "VGX", "WNXM",
    "BOND", "LOOM", "OAX", "MULTI", "KP3R", "AKRO", "BLZ", "WRX", "SNXXB", "MSTRB",
    "GBP", "TRY", "BRL", "ARS",
}

_CACHE_TECNICO = {}

# ==============================================================================
# 2. UTILIDADES DE FECHA Y FORMATO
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

def _normalizar_sym_base(raw):
    if raw is None:
        return "", ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT"):
        base = s[:-4]
    else:
        base = s
    if not base or not base.isalnum() or base in EXCL_BASE:
        return "", ""
    if any(base.endswith(suf) and len(base) > 4 for suf in ("UP", "DOWN", "BULL", "BEAR")):
        return "", ""
    return f"{base}USDT", base

def _a_float_seguro(val, default=0.0) -> float:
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

# ==============================================================================
# 3. CONEXIÓN A BINANCE Y ANÁLISIS TÉCNICO
# ==============================================================================
def crear_sesion_binance() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json",
        "Cache-Control": "no-cache",
    })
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

def analizar_tecnico_pre_explosion(session: requests.Session, symbol: str) -> dict:
    if symbol in _CACHE_TECNICO:
        return dict(_CACHE_TECNICO[symbol])
    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r1d = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1d", "limit": 90}, timeout=7)
            if r1d.status_code == 429:
                time.sleep(0.5)
                continue
            r1h = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1h", "limit": 25}, timeout=7)
            r15 = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "15m", "limit": 12}, timeout=7)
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
                if caida_3d <= -12.0:
                    est_1d = "Caída Libre 1d"
                elif pos_rango <= 35:
                    est_1d = "Suelo / Base 1d"
                elif pos_rango <= 65:
                    est_1d = "Recuperación 1d"
                else:
                    est_1d = "Tramo Alto 1d"
                score = 35
                if vol_surge >= 1.6:
                    score += 22
                elif vol_surge >= 1.2:
                    score += 14
                if 45.0 <= rsi_1h <= 68.0:
                    score += 15
                if var_1h > 0 and var_15m >= 0:
                    score += 12
                if est_1d in ("Suelo / Base 1d", "Recuperación 1d"):
                    score += 10
                if est_1d == "Caída Libre 1d":
                    score -= 30
                out = {
                    "ok": True,
                    "score_tecnico": max(10, min(98, score)),
                    "var_1h": var_1h,
                    "var_15m": var_15m,
                    "rsi_1h": rsi_1h,
                    "vol_surge": vol_surge,
                    "pos_rango_1d": pos_rango,
                    "estructura_1d": est_1d,
                }
                _CACHE_TECNICO[symbol] = out
                return dict(out)
        except Exception:
            continue
    return {"ok": False, "score_tecnico": 0}

# ==============================================================================
# 4. LECTURA DIRECTA DEL EXCEL DE CAZADOR TÁCTICO Y EXCEL HISTÓRICO PRE-EXPLOSIÓN
# ==============================================================================
def _leer_hoja_limpia(path: str, sheet: str) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    hdr_idx = None
    for idx in range(min(10, len(raw))):
        vals = [str(v).strip() for v in raw.iloc[idx] if pd.notna(v)]
        if any(v.upper() in ("MONEDA", "TICKER", "BLOQUE", "SETUP", "ID") for v in vals):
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

def cargar_puente_cazador_tactico(fecha_hoy: str) -> dict:
    """
    Lee directamente la fuente de verdad de Etapa 1:
    1) HISTORICO_CAZADOR_TACTICO*.xlsx (2_RADAR_ACTIVO_IA y 3_REGISTRO_MAESTRO)
    2) historial_perlas.json (activas, posta, graduadas_pre_explosion)
    3) reporte_ia_tactico.json (prioridad_etapa2, seguimiento_semanal)
    """
    puente = {}
    caz_files = sorted(glob.glob("HISTORICO_CAZADOR_TACTICO*.xlsx"), key=lambda p: -os.path.getmtime(p))

    for ruta_caz in caz_files[:1]:
        try:
            xls = pd.ExcelFile(ruta_caz)
            hojas = set(xls.sheet_names)

            if "2_RADAR_ACTIVO_IA" in hojas:
                df_act = _leer_hoja_limpia(ruta_caz, "2_RADAR_ACTIVO_IA")
                for _, row in df_act.iterrows():
                    sym, base = _normalizar_sym_base(row.get("MONEDA"))
                    if not sym:
                        continue
                    etapa_e1 = str(row.get("ETAPA") or "VERDE").strip().upper()
                    blind = _a_float_seguro(row.get("BLINDAJE %"), 0.75)
                    if blind <= 1.0:
                        blind = round(blind * 100.0, 1)
                    p_ini = _a_float_seguro(row.get("PRECIO INICIO"), 0.0)
                    est_1d = str(row.get("ESTRUCTURA 1D") or "Suelo / Base 1d").strip()
                    vent = str(row.get("VENTANA SIMILITUD") or "0-2 días").strip()
                    dictamen = str(row.get("DICTAMEN ASISTENTE IA") or "").strip()
                    accion = str(row.get("ACCIÓN MATRIZ") or "").strip()

                    m_ob = re.search(r"OB\s*([0-9]+(?:\.[0-9]+)?)x", dictamen, re.IGNORECASE)
                    ob_ratio = float(m_ob.group(1)) if m_ob else 1.15
                    m_rep = re.search(r"Rep\s*(\d+)", dictamen, re.IGNORECASE)
                    rep_e1 = int(m_rep.group(1)) if m_rep else 1
                    m_fib = re.search(r"Fib\s*\(([0-9.]+)\)", dictamen, re.IGNORECASE)
                    fib_val = float(m_fib.group(1)) if m_fib else 0.50

                    puente[sym] = {
                        "symbol": sym,
                        "ticker": base,
                        "etapa_e1": etapa_e1,
                        "blindaje_e1": blind,
                        "precio_e1": p_ini,
                        "estructura_1d_e1": est_1d,
                        "ventana_e1": vent,
                        "dictamen_e1": dictamen,
                        "accion_e1": accion,
                        "ob_ratio_e1": ob_ratio,
                        "fib_e1": fib_val,
                        "rep_e1": rep_e1,
                        "fecha_e1": fecha_hoy,
                        "en_radar_activo_e1": True,
                    }

            if "3_REGISTRO_MAESTRO" in hojas:
                df_reg = _leer_hoja_limpia(ruta_caz, "3_REGISTRO_MAESTRO")
                if "Moneda" in df_reg.columns:
                    df_reg["base_clean"] = df_reg["Moneda"].astype(str).str.strip().str.upper()
                    for base, grp in df_reg.groupby("base_clean"):
                        sym, b_ok = _normalizar_sym_base(base)
                        if not sym:
                            continue
                        wins_8 = 0
                        if "Resultado Auditado" in grp.columns:
                            wins_8 = int(grp["Resultado Auditado"].astype(str).str.contains("REBOTE_EXITOSO", na=False).sum())
                        rep_tot = int(len(grp))
                        ult_fila = grp.iloc[-1]
                        cat_ult = str(ult_fila.get("Catalogación") or "VERDE").strip().upper()
                        f_ult = str(ult_fila.get("Fecha") or fecha_hoy)[:10]
                        p_ult = _a_float_seguro(ult_fila.get("Precio Inicial ($)"), 0.0)
                        esc_si = False
                        if "Escalada Color (🟢->🟡->🔴)" in grp.columns:
                            esc_si = bool(grp["Escalada Color (🟢->🟡->🔴)"].astype(str).str.startswith("SI").any())

                        if sym not in puente:
                            puente[sym] = {
                                "symbol": sym,
                                "ticker": b_ok,
                                "etapa_e1": "ROJO" if "ROJ" in cat_ult else ("AMARILLO" if "AMARILL" in cat_ult else "VERDE"),
                                "blindaje_e1": 85.0 if "ROJ" in cat_ult else 72.0,
                                "precio_e1": p_ult,
                                "estructura_1d_e1": str(ult_fila.get("Estructura 1D") or "Suelo / Base 1d"),
                                "ventana_e1": str(ult_fila.get("Ventana Tiempo Subida (Similitud)") or "0-2 días"),
                                "dictamen_e1": str(ult_fila.get("Motivo / Diagnóstico 6 Leyes") or ""),
                                "accion_e1": str(ult_fila.get("Entrega a Pre-Explosión (Ley 1)") or ""),
                                "ob_ratio_e1": 1.15,
                                "fib_e1": _a_float_seguro(ult_fila.get("Fibonacci"), 0.5),
                                "rep_e1": rep_tot,
                                "fecha_e1": f_ult,
                                "en_radar_activo_e1": False,
                            }
                        puente[sym]["rep_hist_e1"] = rep_tot
                        puente[sym]["wins_hist_e1"] = wins_8
                        puente[sym]["escalo_hist_e1"] = esc_si
        except Exception as e:
            log.warning(f"No se pudo leer puente desde {ruta_caz}: {e}")

    # Complementar con historial_perlas.json (claves reales de bot_tactico v6.4)
    if os.path.exists(HISTORIAL_PERLAS_FILE):
        try:
            with open(HISTORIAL_PERLAS_FILE, "r", encoding="utf-8") as f:
                dp = json.load(f)
            if isinstance(dp, dict):
                for clave_p in ("graduadas_pre_explosion", "activas", "posta"):
                    bloque = dp.get(clave_p)
                    if not isinstance(bloque, dict):
                        continue
                    for k, info in bloque.items():
                        if not isinstance(info, dict):
                            continue
                        sym, base = _normalizar_sym_base(info.get("symbol") or info.get("base") or k)
                        if not sym:
                            continue
                        et_raw = str(info.get("etapa") or info.get("fase") or info.get("semaforo") or "VERDE").upper()
                        et_norm = "ROJO" if "ROJ" in et_raw else ("AMARILLO" if "AMARILL" in et_raw else "VERDE")
                        blind = _a_float_seguro(info.get("blindaje_pct") or info.get("prob_conv_est"), 75.0)
                        if blind <= 1.0:
                            blind = round(blind * 100.0, 1)
                        p_ref = _a_float_seguro(info.get("precio_ref") or info.get("precio_entrada") or info.get("precio_inicial"), 0.0)
                        f_iso = str(info.get("fecha_iso") or info.get("fecha") or fecha_hoy)[:10]

                        if sym not in puente:
                            puente[sym] = {
                                "symbol": sym,
                                "ticker": base,
                                "etapa_e1": et_norm,
                                "blindaje_e1": blind,
                                "precio_e1": p_ref,
                                "estructura_1d_e1": str(info.get("estructura_1d") or "Suelo / Base 1d"),
                                "ventana_e1": str(info.get("ventana_tiempo_est") or "0-2 días"),
                                "dictamen_e1": str(info.get("motivo") or "Sincronizada desde historial_perlas.json"),
                                "accion_e1": "PRIORIDAD_ETAPA_2",
                                "ob_ratio_e1": _a_float_seguro(info.get("ob_ratio"), 1.15),
                                "fib_e1": _a_float_seguro(info.get("fibonacci"), 0.5),
                                "rep_e1": int(_a_float_seguro(info.get("recurrencia_cazador") or info.get("veces"), 1)),
                                "fecha_e1": f_iso,
                                "en_radar_activo_e1": True,
                            }
                        else:
                            if et_norm == "ROJO":
                                puente[sym]["etapa_e1"] = "ROJO"
                            puente[sym]["blindaje_e1"] = max(puente[sym]["blindaje_e1"], blind)
        except Exception as e:
            log.warning(f"Error leyendo {HISTORIAL_PERLAS_FILE}: {e}")

    # Complementar con reporte_ia_tactico.json
    if os.path.exists(REPORTE_IA_TACTICO_FILE):
        try:
            with open(REPORTE_IA_TACTICO_FILE, "r", encoding="utf-8") as f:
                rt = json.load(f)
            if isinstance(rt, dict):
                for lista_k in ("prioridad_etapa2", "seguimiento_semanal"):
                    for it in rt.get(lista_k) or []:
                        if not isinstance(it, dict):
                            continue
                        sym, base = _normalizar_sym_base(it.get("symbol") or it.get("base"))
                        if not sym:
                            continue
                        et_raw = str(it.get("etapa") or "ROJO").upper()
                        et_norm = "ROJO" if "ROJ" in et_raw else ("AMARILLO" if "AMARILL" in et_raw else "VERDE")
                        blind = _a_float_seguro(it.get("blindaje_pct"), 85.0)
                        if blind <= 1.0:
                            blind = round(blind * 100.0, 1)
                        if sym not in puente:
                            puente[sym] = {
                                "symbol": sym,
                                "ticker": base,
                                "etapa_e1": et_norm,
                                "blindaje_e1": blind,
                                "precio_e1": _a_float_seguro(it.get("precio_entrada"), 0.0),
                                "estructura_1d_e1": str(it.get("estructura_1d") or "Suelo / Base 1d"),
                                "ventana_e1": str(it.get("ventana_tiempo_est") or "0-2 días"),
                                "dictamen_e1": str(it.get("dictamen") or ""),
                                "accion_e1": "PRIORIDAD_ETAPA_2",
                                "ob_ratio_e1": _a_float_seguro(it.get("ob_ratio"), 1.15),
                                "fib_e1": _a_float_seguro(it.get("fibonacci"), 0.5),
                                "rep_e1": int(_a_float_seguro(it.get("recurrencia"), 1)),
                                "fecha_e1": fecha_hoy,
                                "en_radar_activo_e1": True,
                            }
                        else:
                            puente[sym]["en_radar_activo_e1"] = True
                            if et_norm == "ROJO":
                                puente[sym]["etapa_e1"] = "ROJO"
                            puente[sym]["blindaje_e1"] = max(puente[sym]["blindaje_e1"], blind)
        except Exception as e:
            log.warning(f"Error leyendo {REPORTE_IA_TACTICO_FILE}: {e}")

    log.info(f"Puente Cazador Táctico cargado: {len(puente)} monedas sincronizadas desde Etapa 1.")
    return puente

def cargar_base_excel_existente() -> dict:
    candidatos = sorted(
        glob.glob("AUDITORIA_PRE_EXPLOSION*.xlsx"),
        key=lambda p: -os.path.getmtime(p),
    )
    resultado = {
        "ruta_base": "",
        "tiene_hojas_10": False,
        "trazabilidad": pd.DataFrame(),
        "ranking": pd.DataFrame(),
        "registro_maestro": pd.DataFrame(),
        "catalogo_respaldo": pd.DataFrame(),
        "activo_respaldo": pd.DataFrame(),
        "corte_respaldo": pd.DataFrame(),
        "freq_por_moneda": {},
        "otros_archivos_duplicados": [],
    }

    for ruta in candidatos:
        try:
            xls = pd.ExcelFile(ruta)
            hojas = set(xls.sheet_names)
            tiene_hist_10 = all(
                h in hojas
                for h in ("1_RESUMEN_MENSUAL_IA", "3_REGISTRO_MAESTRO", "6_TRAZABILIDAD_Y_PATRONES")
            )
            if tiene_hist_10:
                resultado["ruta_base"] = ruta
                resultado["tiene_hojas_10"] = True
            elif not resultado["ruta_base"]:
                resultado["ruta_base"] = ruta

            if resultado["trazabilidad"].empty and "6_TRAZABILIDAD_Y_PATRONES" in hojas:
                resultado["trazabilidad"] = _leer_hoja_limpia(ruta, "6_TRAZABILIDAD_Y_PATRONES")
            if resultado["ranking"].empty and "4_RANKING_MONEDAS" in hojas:
                resultado["ranking"] = _leer_hoja_limpia(ruta, "4_RANKING_MONEDAS")
            if resultado["registro_maestro"].empty and "3_REGISTRO_MAESTRO" in hojas:
                resultado["registro_maestro"] = _leer_hoja_limpia(ruta, "3_REGISTRO_MAESTRO")
            if resultado["catalogo_respaldo"].empty and "3_CATALOGO_339_MONEDAS" in hojas:
                resultado["catalogo_respaldo"] = _leer_hoja_limpia(ruta, "3_CATALOGO_339_MONEDAS")
            if resultado["activo_respaldo"].empty and "1_PRE_EXPLOSION_ACTIVO" in hojas:
                resultado["activo_respaldo"] = _leer_hoja_limpia(ruta, "1_PRE_EXPLOSION_ACTIVO")
            if resultado["corte_respaldo"].empty and "8_CORTE_NUEVO_CRUZADO" in hojas:
                resultado["corte_respaldo"] = _leer_hoja_limpia(ruta, "8_CORTE_NUEVO_CRUZADO")
        except Exception as e:
            log.warning(f"No se pudo leer '{ruta}': {e}")

    df_reg = resultado["registro_maestro"]
    df_cat = resultado["catalogo_respaldo"]
    df_act = resultado["activo_respaldo"]
    df_corte = resultado["corte_respaldo"]
    freq_map = {}

    if not df_reg.empty and "Moneda" in df_reg.columns and "Fecha" in df_reg.columns:
        tmp = df_reg.copy()
        tmp["sym"] = tmp["Moneda"].astype(str).str.strip().str.upper()
        tmp["dt"] = pd.to_datetime(tmp["Fecha"], errors="coerce")
        tmp["mes"] = tmp["dt"].dt.to_period("M").astype(str)
        for sym, grp in tmp.groupby("sym"):
            if sym and sym != "NAN":
                freq_map[sym] = {
                    "senales_hist": int(len(grp)),
                    "oct_2026": int((grp["mes"] == "2026-10").sum()),
                    "nov_2026": int((grp["mes"] == "2026-11").sum()),
                }

    for df_src, col_tk, col_ap, col_oct, col_nov in [
        (df_cat, "Moneda", "Apariciones", "Oct_Señales", "Nov_Señales"),
        (df_act, "Ticker", "Apariciones", "Oct", "Nov"),
        (df_corte, "Ticker", "Apariciones", "Oct", "Nov"),
    ]:
        if not df_src.empty and col_tk in df_src.columns:
            for _, row in df_src.iterrows():
                sym = str(row.get(col_tk) or "").strip().upper()
                if sym and sym != "NAN":
                    ap_v = int(pd.to_numeric(row.get(col_ap), errors="coerce") or 1)
                    prev = freq_map.get(sym, {"senales_hist": 0, "oct_2026": 0, "nov_2026": 0})
                    freq_map[sym] = {
                        "senales_hist": max(prev["senales_hist"], ap_v),
                        "oct_2026": max(prev["oct_2026"], int(pd.to_numeric(row.get(col_oct), errors="coerce") or 0)),
                        "nov_2026": max(prev["nov_2026"], int(pd.to_numeric(row.get(col_nov), errors="coerce") or 0)),
                    }

    resultado["freq_por_moneda"] = freq_map
    resultado["otros_archivos_duplicados"] = [
        p for p in candidatos if os.path.abspath(p) != os.path.abspath(EXCEL_PRE_FILE)
    ]
    return resultado

# ==============================================================================
# 5. PASOS DEL PIPELINE EN CADENA
# ==============================================================================
def paso_1_hidratar_registro(ctx: dict) -> dict:
    dt_art = _extraer_dt_art(ctx)
    ctx["dt_art"] = dt_art
    fecha_hoy = dt_art.strftime("%Y-%m-%d")
    ts_now = dt_art.strftime("%Y-%m-%d %H:%M")
    log.info(f"[PASO 1/6] Hidratando registro y sincronizando Cazador Táctico ({fecha_hoy})...")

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

    puente_caz = cargar_puente_cazador_tactico(fecha_hoy)
    reg = data["registro_verdes"]
    ultimas_cazador_syms = set()

    for sym, info_c in puente_caz.items():
        if info_c.get("en_radar_activo_e1"):
            ultimas_cazador_syms.add(sym)
        base = info_c["ticker"]
        etapa_e1 = info_c.get("etapa_e1", "VERDE")
        blind_e1 = float(info_c.get("blindaje_e1") or 75.0)
        rep_e1 = max(int(info_c.get("rep_e1") or 1), int(info_c.get("rep_hist_e1") or 1))
        wins_e1 = int(info_c.get("wins_hist_e1") or 0)

        if sym not in reg:
            reg[sym] = {
                "symbol": sym,
                "ticker": base,
                "fecha_verde": str(info_c.get("fecha_e1") or fecha_hoy)[:10],
                "ts_verde": ts_now,
                "precio_verde": float(info_c.get("precio_e1") or 0.0),
                "es_oro": bool(blind_e1 >= 90.0 or etapa_e1 == "ROJO"),
                "origen": "CAZADOR_TACTICO",
                "estado": "PENDIENTE",
                "cumple_ley1": True,
                "recurrencia_cazador": rep_e1,
                "apariciones_total": rep_e1,
                "ganadoras_hist": wins_e1,
                "color_actual": etapa_e1,
                "blindaje_e1": blind_e1,
                "ob_ratio_e1": float(info_c.get("ob_ratio_e1") or 1.15),
                "fib_e1": float(info_c.get("fib_e1") or 0.50),
                "ventana_tiempo_est": str(info_c.get("ventana_e1") or "0-2 días"),
                "estructura_actual": str(info_c.get("estructura_1d_e1") or "Suelo / Base 1d"),
                "dictamen_e1": str(info_c.get("dictamen_e1") or ""),
                "fecha_ganadora": "",
                "precio_ganadora": 0.0,
                "subida_real_pct": 0.0,
                "subida_24h_dia_pct": 0.0,
                "dias_demora": None,
            }
        else:
            reg[sym]["origen"] = "CAZADOR_TACTICO"
            reg[sym]["color_actual"] = etapa_e1
            reg[sym]["blindaje_e1"] = max(float(reg[sym].get("blindaje_e1") or 0.0), blind_e1)
            reg[sym]["ob_ratio_e1"] = float(info_c.get("ob_ratio_e1") or reg[sym].get("ob_ratio_e1") or 1.15)
            reg[sym]["fib_e1"] = float(info_c.get("fib_e1") or reg[sym].get("fib_e1") or 0.50)
            reg[sym]["ventana_tiempo_est"] = str(info_c.get("ventana_e1") or reg[sym].get("ventana_tiempo_est") or "0-2 días")
            reg[sym]["dictamen_e1"] = str(info_c.get("dictamen_e1") or reg[sym].get("dictamen_e1") or "")
            reg[sym]["recurrencia_cazador"] = max(int(reg[sym].get("recurrencia_cazador") or 1), rep_e1)
            reg[sym]["apariciones_total"] = max(int(reg[sym].get("apariciones_total") or 1), rep_e1)
            reg[sym]["ganadoras_hist"] = max(int(reg[sym].get("ganadoras_hist") or 0), wins_e1)
            if blind_e1 >= 90.0 or etapa_e1 == "ROJO":
                reg[sym]["es_oro"] = True
            if info_c.get("escalo_hist_e1"):
                reg[sym]["escalo_color"] = "🚀 SÍ (🟢->🟡->🔴)"

    ctx["puente_cazador"] = puente_caz
    ctx["ultimas_cazador_syms"] = ultimas_cazador_syms
    ctx["base_excel"] = cargar_base_excel_existente()
    data["ultima_actualizacion"] = ts_now
    ctx["data_ganadoras"] = data
    ctx["fecha_hoy"] = fecha_hoy
    ctx["ts_now"] = ts_now
    return ctx

def paso_2_obtener_mercado(ctx: dict) -> dict:
    log.info("[PASO 2/6] Consultando mercado en Binance...")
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
        base = sym[:-4]
        if base in EXCL_BASE or any(x in base for x in ["UP", "DOWN", "BULL", "BEAR"]):
            continue
        try:
            lp = float(t["lastPrice"])
            pct = float(t["priceChangePercent"])
            vq = float(t["quoteVolume"])
            hp = float(t["highPrice"])
            lowp = float(t["lowPrice"])
            if lp <= 0:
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

def _estimar_prob_rebote_real(app: int, gan: int, pos_r: float, est_str: str, esc_str: str) -> float:
    base = 0.44
    if app >= 25:
        base += 0.16
    elif app >= 12:
        base += 0.12
    elif app >= 6:
        base += 0.08
    if gan >= 1:
        base += min(0.16, 0.08 + gan * 0.02)
    est_u = est_str.upper()
    if pos_r <= 0.35 or "SUELO" in est_u or "BASE" in est_u or "PISO" in est_u:
        base += 0.08
    if "SÍ" in esc_str.upper() or "SI" in esc_str.upper() or "🚀" in esc_str:
        base += 0.06
    return round(min(0.92, max(0.35, base)), 3)

def _evaluar_checklist_3_niveles(r: dict) -> dict:
    app = float(r.get("apariciones_total") or 0)
    prob_reb = float(r.get("prob_rebote_pct") or 0.0)
    esc_raw = str(r.get("escalo_color") or "").strip().upper()
    est_raw = str(r.get("estructura_actual") or "").strip().upper()

    f_ap = 1 if app >= CHECKLIST_MIN_APARICIONES else 0
    f_reb = 1 if prob_reb >= CHECKLIST_MIN_PROB_REBOTE else 0
    f_esc = 1 if ("SÍ" in esc_raw or "SI" in esc_raw or "🚀" in esc_raw) else 0
    f_est = 0 if "AGOTADA" in est_raw else 1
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
        ref = "+8% a +20% (rebote 0-3d)"
    else:
        ref = "+8% a +15% (ventana 0-3d)"

    return {
        "pts": pts,
        "nivel": nivel,
        "ref": ref,
        "f_ap": f_ap,
        "f_reb": f_reb,
        "f_esc_est": f_esc + f_est,
    }

def _catalogar_fila(r: dict) -> str:
    chk = _evaluar_checklist_3_niveles(r)
    tags = [chk["nivel"]]
    app = float(r.get("apariciones_total") or 0)
    gan = float(r.get("ganadoras_hist") or 0)
    prob_reb = float(r.get("prob_rebote_pct") or 0.5)
    pos_r = float(r.get("pos_rango_pct") if r.get("pos_rango_pct") is not None else 0.5)
    esc = str(r.get("escalo_color") or "")
    est = str(r.get("estructura_actual") or "")
    if app >= 20 and ("SÍ" in esc.upper() or prob_reb >= 0.68):
        tags.append("MONEDA_RESORTE")
    elif app >= 10:
        tags.append("REINCIDENTE")
    if gan >= 1:
        tags.append("CON_HISTORIAL_GANADOR")
    if (pos_r <= 0.35) or ("PISO" in est.upper()) or ("BASE" in est.upper()):
        tags.append("EN_BASE_PISO")
    return " | ".join(tags)

def construir_embudo_top10_top5(activas_ranking: list) -> tuple:
    """
    Implementa el embudo exacto solicitado para Matriz Central y Jefatura:
    1) TOP 10 POTENCIAL (99%): las 10 mejores candidatas maduras en piso sin FOMO.
    2) TOP 5 ROJAS COMPRIMIDAS: las 5 mejores en ROJO comprimidas y listas para operar.
    """
    elegibles = []
    for c in activas_ranking:
        if c.get("estado") != "PENDIENTE":
            continue
        est_1d = str(c.get("estructura_1d") or c.get("estructura_actual") or "")
        if "CAÍDA LIBRE" in est_1d.upper():
            continue
        pct_24h = float(c.get("subida_24h_dia_pct") or 0.0)
        sub_v = float(c.get("subida_real_pct") or 0.0)
        if pct_24h > 14.0 or sub_v > 8.5 or pct_24h < -5.5:
            continue

        etapa_e1 = str(c.get("color_actual") or "VERDE").upper()
        blind_e1 = float(c.get("blindaje_e1") or 70.0)
        prob_rojo = float(c.get("prob_rojo_pct") or 50.0)
        score_tec = float(c.get("score_tecnico") or 50.0)
        vol_surge = float(c.get("vol_surge") or 1.0)
        ob_ratio = float(c.get("ob_ratio_e1") or 1.10)
        rsi_1h = float(c.get("rsi_1h") or 50.0)
        chk_pts = int(c.get("checklist_pts") or 0)
        rec_caz = 1 if c.get("reciente_cazador") else 0
        en_suelo = 1 if ("SUELO" in est_1d.upper() or "BASE" in est_1d.upper()) else 0

        # Puntaje compuesto de potencial (0 - 100)
        score_potencial = (
            (blind_e1 * 0.35)
            + (prob_rojo * 0.25)
            + (score_tec * 0.15)
            + (chk_pts * 4.0)
            + (en_suelo * 6.0)
            + (rec_caz * 5.0)
            + min(6.0, max(0.0, (ob_ratio - 1.0) * 12.0))
        )
        score_potencial = round(min(99.5, score_potencial), 1)

        es_roja = ("ROJ" in etapa_e1) or (prob_rojo >= 72.0)
        esta_comprimida = (
            es_roja
            and (ob_ratio >= 1.05 or vol_surge >= 1.15)
            and (38.0 <= rsi_1h <= 70.0)
            and (-4.5 <= pct_24h <= 8.5)
        )

        p_act = float(c.get("precio_actual") or 0.0)
        stop_sug = round(p_act * (1.0 - 0.035), 8) if p_act > 0 else 0.0
        tp1_sug = round(p_act * (1.0 + 0.080), 8) if p_act > 0 else 0.0

        item_op = dict(c)
        item_op["score_potencial_99"] = score_potencial
        item_op["es_roja_confirmada"] = es_roja
        item_op["esta_comprimida"] = esta_comprimida
        item_op["precio_entrada_sug"] = p_act
        item_op["stop_loss_sug"] = stop_sug
        item_op["tp1_sug"] = tp1_sug
        elegibles.append(item_op)

    # Filtro 1: TOP 10 POTENCIAL (99%)
    elegibles.sort(
        key=lambda x: (
            x["es_roja_confirmada"],
            x["score_potencial_99"],
            x.get("blindaje_e1", 0),
            x.get("prob_rojo_pct", 0),
        ),
        reverse=True,
    )
    top_10_potencial = elegibles[:10]
    for idx, it in enumerate(top_10_potencial, 1):
        it["rank_top10"] = idx

    # Filtro 2: TOP 5 ROJAS COMPRIMIDAS LISTAS PARA OPERAR (dentro del Top 10)
    rojas_comp = [x for x in top_10_potencial if x["es_roja_confirmada"] and x["esta_comprimida"]]
    if len(rojas_comp) < 5:
        for x in top_10_potencial:
            if x not in rojas_comp and x["es_roja_confirmada"]:
                rojas_comp.append(x)
            if len(rojas_comp) == 5:
                break
    if len(rojas_comp) < 5:
        for x in top_10_potencial:
            if x not in rojas_comp:
                rojas_comp.append(x)
            if len(rojas_comp) == 5:
                break

    top_5_operar = rojas_comp[:5]
    set_top5 = {x["symbol"] for x in top_5_operar}

    for idx, it in enumerate(top_5_operar, 1):
        it["rank_top5"] = idx
        it["estado_embudo"] = f"🔥 TOP 5 OPERAR (#{idx}) • ROJA COMPRIMIDA"
        it["accion_matriz_e2"] = "EJECUTAR_COMPRA_INMEDIATA"

    for it in top_10_potencial:
        if it["symbol"] not in set_top5:
            it["rank_top5"] = 0
            it["estado_embudo"] = f"👁️ TOP 10 POTENCIAL (#{it['rank_top10']}) • VIGILAR GATILLO"
            it["accion_matriz_e2"] = "VIGILAR_COMPRESION"

    return top_10_potencial, top_5_operar

def paso_3_evaluar_verdes_y_perdedoras(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 3/6] Evaluando evolución, checklist 3 niveles y embudo Top 10 -> Top 5...")
    data = ctx["data_ganadoras"]
    reg = data.setdefault("registro_verdes", {})
    mapa_mkt = ctx["mapa_mkt"]
    web_spot = ctx["web_spot"]
    fecha_hoy = ctx["fecha_hoy"]
    hoy_dt = _extraer_dt_art(ctx).date()
    ultimas_cazador = ctx.get("ultimas_cazador_syms", set())

    perdedoras = sorted([x for x in web_spot if x["pct_24h"] < 0], key=lambda k: k["pct_24h"])[:10]
    mapa_perdedoras = {}
    for p in perdedoras:
        if p["pct_24h"] <= -10.0 or p["pos_rango_24h"] <= 0.12:
            p["estado_perd"] = "CAÍDA LIBRE"
        elif p["pos_rango_24h"] <= 0.30:
            p["estado_perd"] = "ZONA DE PISO / REBOTE"
        else:
            p["estado_perd"] = "RETROCESO CONTENIDO"
        mapa_perdedoras[p["symbol"]] = p

    ganadoras_24h = sorted([x for x in web_spot if x["pct_24h"] >= UMBRAL_GANADORA_PCT], key=lambda k: k["pct_24h"], reverse=True)[:10]

    base_excel = ctx.get("base_excel", {})
    df_traz = base_excel.get("trazabilidad", pd.DataFrame())
    df_rk = base_excel.get("ranking", pd.DataFrame())
    df_cat_resp = base_excel.get("catalogo_respaldo", pd.DataFrame())
    df_act_resp = base_excel.get("activo_respaldo", pd.DataFrame())
    df_corte_resp = base_excel.get("corte_respaldo", pd.DataFrame())
    freq_map = base_excel.get("freq_por_moneda", {})

    traz_lookup = {}

    for df_src, col_tk in [(df_act_resp, "Ticker"), (df_corte_resp, "Ticker")]:
        if not df_src.empty and col_tk in df_src.columns:
            for _, row in df_src.iterrows():
                tk = str(row.get(col_tk) or "").strip().upper()
                if tk and tk != "NAN":
                    d = traz_lookup.setdefault(tk, {})
                    ap_v = pd.to_numeric(row.get("Apariciones"), errors="coerce")
                    if pd.notna(ap_v):
                        d["apariciones"] = max(float(d.get("apariciones") or 0), float(ap_v))
                    gan_h = pd.to_numeric(row.get("Ganadoras Hist."), errors="coerce")
                    est_r = str(row.get("Estado") or "").strip().upper()
                    gan_tot = max(int(gan_h) if pd.notna(gan_h) else 0, 1 if est_r == "GANADORA" else 0)
                    d["ganadoras_hist"] = max(int(d.get("ganadoras_hist") or 0), gan_tot)
                    esc_s = str(row.get("Escaló Color") or "").strip()
                    if esc_s and esc_s.upper() != "NAN" and "(AUTO)" not in esc_s.upper():
                        d["escalo_color"] = esc_s

    if not df_cat_resp.empty and "Moneda" in df_cat_resp.columns:
        for _, row in df_cat_resp.iterrows():
            tk = str(row.get("Moneda") or "").strip().upper()
            if tk and tk != "NAN":
                d = traz_lookup.setdefault(tk, {})
                ap_v = pd.to_numeric(row.get("Apariciones"), errors="coerce")
                if pd.notna(ap_v):
                    d["apariciones"] = max(float(d.get("apariciones") or 0), float(ap_v))
                gan_v = pd.to_numeric(row.get("Ganadoras"), errors="coerce")
                if pd.notna(gan_v):
                    d["ganadoras_hist"] = max(int(d.get("ganadoras_hist") or 0), int(gan_v))
                pr_v = pd.to_numeric(row.get("Prob. Rebote %"), errors="coerce")
                if pd.notna(pr_v) and float(pr_v) != 0.5:
                    d["prob_rebote_pct"] = float(pr_v)
                est_s = str(row.get("Estructura Actual") or "").strip()
                if est_s and est_s.upper() != "NAN":
                    d["estructura_actual"] = est_s
                col_s = str(row.get("Color Actual") or "").strip()
                if col_s and col_s.upper() != "NAN":
                    d["color_actual"] = col_s
                esc_s = str(row.get("Escaló Color") or "").strip()
                if esc_s and esc_s.upper() != "NAN" and "(AUTO)" not in esc_s.upper():
                    d["escalo_color"] = esc_s

    if not df_traz.empty and "Moneda" in df_traz.columns:
        for _, row in df_traz.iterrows():
            tk = str(row.get("Moneda") or "").strip().upper()
            if tk and tk != "NAN":
                d = traz_lookup.setdefault(tk, {})
                d["apariciones"] = pd.to_numeric(row.get("Apariciones"), errors="coerce")
                d["color_actual"] = str(row.get("Color Actual") or "")
                d["escalo_color"] = str(row.get("Escaló Color") or "")
                d["pos_rango_pct"] = pd.to_numeric(row.get("Pos. Rango %"), errors="coerce")
                d["estructura_actual"] = str(row.get("Estructura Actual") or "")
                d["prob_rebote_pct"] = pd.to_numeric(row.get("Prob. Rebote %"), errors="coerce")

    if not df_rk.empty and "Moneda" in df_rk.columns:
        for _, row in df_rk.iterrows():
            tk = str(row.get("Moneda") or "").strip().upper()
            if tk and tk != "NAN":
                d = traz_lookup.setdefault(tk, {})
                d["ganadoras_hist"] = pd.to_numeric(row.get("Ganadoras"), errors="coerce")
                d["repeticiones_hist"] = pd.to_numeric(row.get("Repeticiones"), errors="coerce")

    alertas_disparo = []
    activas_ranking = []

    for sym, info in list(reg.items()):
        mkt = mapa_mkt.get(sym)
        if not mkt:
            continue
        tk = str(info.get("ticker") or sym[:-4]).upper()
        p_ini = float(info.get("precio_verde") or 0.0)
        p_act = float(mkt["precio_f"])
        if p_ini <= 0:
            info["precio_verde"] = p_act
            p_ini = p_act
        subida_acum = round(((p_act - p_ini) / p_ini) * 100, 2)
        f_verde = _parsear_fecha(info.get("fecha_verde", fecha_hoy))
        dias_trans = max(0, (hoy_dt - f_verde).days)
        estado_prev = str(info.get("estado") or "PENDIENTE").upper()
        perd_info = mapa_perdedoras.get(sym)

        info["ticker"] = tk
        info["precio_actual"] = p_act
        info["subida_real_pct"] = max(float(info.get("subida_real_pct") or 0.0), subida_acum)
        info["subida_24h_dia_pct"] = round(mkt["pct_24h"], 2)
        info["vol_24h_m"] = round(float(mkt.get("vol_total", 0.0)) / 1e6, 2)
        info["dias_desde_verde"] = dias_trans
        info["reciente_cazador"] = sym in ultimas_cazador

        if subida_acum >= UMBRAL_GANADORA_PCT or mkt["pct_24h"] >= UMBRAL_GANADORA_PCT:
            if estado_prev != "GANADORA":
                info["estado"] = "GANADORA"
                info["fecha_ganadora"] = fecha_hoy
                info["precio_ganadora"] = p_act
                info["dias_demora"] = dias_trans
                alertas_disparo.append({
                    "ticker": tk,
                    "symbol": sym,
                    "p_ini": p_ini,
                    "p_act": p_act,
                    "subida_acum": subida_acum,
                    "pct_24h": mkt["pct_24h"],
                    "dias": dias_trans,
                })
        elif subida_acum <= UMBRAL_STOP_INVALIDACION_PCT or (perd_info and perd_info["estado_perd"] == "CAÍDA LIBRE"):
            info["estado"] = "INVALIDADA"
        elif dias_trans > VENTANA_MADURACION_DIAS and estado_prev == "PENDIENTE":
            info["estado"] = "EXPIRADA"

        t_info = traz_lookup.get(tk, {})
        f_info = freq_map.get(tk, {})
        app_val = t_info.get("apariciones")
        if app_val is None or pd.isna(app_val):
            app_val = f_info.get("senales_hist", info.get("apariciones_total", info.get("recurrencia_cazador", 1)))
        app_int = max(1, int(app_val or 1), int(info.get("apariciones_total") or 1))

        gan_val = t_info.get("ganadoras_hist")
        if gan_val is None or pd.isna(gan_val):
            gan_val = info.get("ganadoras_hist", 0)
        gan_int = max(int(gan_val or 0), int(info.get("ganadoras_hist") or 0), 1 if str(info.get("estado")).upper() == "GANADORA" else 0)

        rep_val = t_info.get("repeticiones_hist")
        if rep_val is None or pd.isna(rep_val):
            rep_val = app_int
        rep_int = max(1, int(rep_val or 1))
        conv_calc = round((gan_int / rep_int) * 100.0, 2) if rep_int > 0 else 0.0

        pos_r = t_info.get("pos_rango_pct")
        if pos_r is None or pd.isna(pos_r):
            pos_r = float(mkt.get("pos_rango_24h", 0.50))
        else:
            pos_r = float(pos_r)

        escalo = str(info.get("escalo_color") or t_info.get("escalo_color") or "")
        if "(AUTO)" in escalo.upper():
            escalo = ""
        estructura = str(info.get("estructura_actual") or t_info.get("estructura_actual") or "")
        if not estructura:
            estructura = "Suelo / Base 1d" if pos_r <= 0.35 else "LATERALIZANDO EN PISO"
        color_act = str(info.get("color_actual") or t_info.get("color_actual") or "VERDE").upper()

        prob_reb = t_info.get("prob_rebote_pct")
        if prob_reb is None or pd.isna(prob_reb) or float(prob_reb) == 0.5:
            prob_reb = _estimar_prob_rebote_real(app_int, gan_int, pos_r, estructura, escalo)
        else:
            prob_reb = float(prob_reb)

        if not escalo and (color_act == "ROJO" or (app_int >= CHECKLIST_MIN_APARICIONES and (gan_int >= 1 or info.get("es_oro")))):
            escalo = "🚀 SÍ (Base→Resorte)"

        info["apariciones_total"] = app_int
        info["oct_senales"] = int(f_info.get("oct_2026", info.get("oct_senales", 0)))
        info["nov_senales"] = int(f_info.get("nov_2026", info.get("nov_senales", 0)))
        info["ganadoras_hist"] = gan_int
        info["conv_calculada_pct"] = conv_calc
        info["prob_rebote_pct"] = round(prob_reb, 3)
        info["pos_rango_pct"] = round(pos_r, 3)
        info["escalo_color"] = escalo
        info["estructura_actual"] = estructura
        info["color_actual"] = color_act

        chk = _evaluar_checklist_3_niveles(info)
        info["checklist_pts"] = chk["pts"]
        info["checklist_nivel"] = chk["nivel"]
        info["checklist_ref"] = chk["ref"]
        info["catalogo_historico"] = _catalogar_fila(info)

        if info.get("estado") in ("PENDIENTE", "GANADORA"):
            tec = analizar_tecnico_pre_explosion(ctx["session"], sym)
            if tec.get("ok"):
                info["score_tecnico"] = tec["score_tecnico"]
                info["rsi_1h"] = tec["rsi_1h"]
                info["vol_surge"] = tec["vol_surge"]
                info["estructura_1d"] = tec["estructura_1d"]
            else:
                info["score_tecnico"] = float(info.get("score_tecnico") or 55.0)
                info["rsi_1h"] = float(info.get("rsi_1h") or 50.0)
                info["vol_surge"] = float(info.get("vol_surge") or 1.1)
                info["estructura_1d"] = estructura

            score_tec = float(info.get("score_tecnico", 55.0))
            vol_m = float(info.get("vol_24h_m", 0.0))
            pct_24h = float(info.get("subida_24h_dia_pct", 0.0))
            vol_surge = float(info.get("vol_surge", 1.0))
            blind_e1 = float(info.get("blindaje_e1") or 70.0)

            # 1) Score Verde (Cazador temprano en piso)
            p_verde = 35.0
            if chk["pts"] == 4:
                p_verde += 12.0
            elif chk["pts"] == 3:
                p_verde += 6.0
            if info.get("reciente_cazador"):
                p_verde += 20.0
            if info.get("es_oro"):
                p_verde += 10.0
            if dias_trans <= 3:
                p_verde += 12.0
            elif dias_trans <= 7:
                p_verde += 5.0
            if -4.5 <= subida_acum <= MAX_SUBIDA_VERDE_BLOQUE_VERDE:
                p_verde += 12.0
            elif subida_acum > MAX_SUBIDA_VERDE_BLOQUE_ROJO:
                p_verde -= 30.0
            if "MONEDA_RESORTE" in info["catalogo_historico"] or "REINCIDENTE" in info["catalogo_historico"]:
                p_verde += 8.0
            info["prioridad_verde_pct"] = int(max(10, min(99, round(p_verde))))

            # 2) Score Amarillo (Evolución Resorte calibrado sin estiramiento)
            p_resorte = (prob_reb * 62.0) + min(18.0, app_int * 0.65)
            if gan_int >= 1:
                p_resorte += min(10.0, 5.0 + gan_int * 2.0)
            if "SÍ" in str(escalo).upper() or "🚀" in str(escalo):
                p_resorte += 8.0
            if vol_surge >= 1.15:
                p_resorte += min(10.0, (vol_surge - 1.0) * 14.0)
            if subida_acum > MAX_SUBIDA_VERDE_BLOQUE_AMARILLO or pct_24h > MAX_SUBIDA_24H_BLOQUE_AMARILLO:
                p_resorte -= 30.0
            info["evolucion_resorte_pct"] = int(max(15, min(96, round(p_resorte))))

            # 3) Score Rojo (Trading del Día: heredando confirmación Rojo de Etapa 1 + técnico intradía)
            p_rojo = (score_tec * 0.45) + (prob_reb * 22.0) + (blind_e1 * 0.22)
            if color_act == "ROJO":
                p_rojo += 12.0
            if chk["pts"] == 4:
                p_rojo += 6.0
            elif chk["pts"] == 3:
                p_rojo += 3.0
            if vol_surge >= 1.3:
                p_rojo += 8.0
            if vol_m >= 1.5:
                p_rojo += 5.0
            if subida_acum > MAX_SUBIDA_VERDE_BLOQUE_ROJO or pct_24h > MAX_SUBIDA_24H_BLOQUE_ROJO:
                p_rojo -= 25.0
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

    # BLOQUE 1: VERDE (Cazador temprano en piso)
    cand_verde = [
        c for c in activas_ranking
        if c.get("estado") == "PENDIENTE"
        and float(c.get("vol_24h_m", 0.0)) >= MIN_VOLUMEN_24H_MILLONES
        and float(c.get("subida_real_pct", 0.0)) <= MAX_SUBIDA_VERDE_BLOQUE_VERDE
        and float(c.get("subida_24h_dia_pct", 0.0)) <= MAX_SUBIDA_24H_BLOQUE_VERDE
        and float(c.get("subida_24h_dia_pct", 0.0)) >= MIN_VAR_24H_OPERABLE
    ]
    if len(cand_verde) < 5:
        extras_v = [
            c for c in activas_ranking
            if c not in cand_verde
            and c.get("estado") == "PENDIENTE"
            and float(c.get("subida_real_pct", 0.0)) <= 7.5
        ]
        cand_verde.extend(sorted(extras_v, key=lambda x: x.get("prioridad_verde_pct", 0), reverse=True)[: 5 - len(cand_verde)])

    top_verde = sorted(
        cand_verde,
        key=lambda x: (x.get("checklist_pts", 0), x.get("reciente_cazador", False), x.get("prioridad_verde_pct", 0), x.get("vol_24h_m", 0.0)),
        reverse=True,
    )[:5]

    # BLOQUE 2: AMARILLO (Resorte - recurrencia >= 6 apariciones y antes del tramo +7.0%)
    cand_amarillo = [
        c for c in activas_ranking
        if c.get("estado") == "PENDIENTE"
        and float(c.get("vol_24h_m", 0.0)) >= MIN_VOLUMEN_24H_MILLONES
        and int(c.get("apariciones_total", 0)) >= CHECKLIST_MIN_APARICIONES
        and float(c.get("subida_real_pct", 0.0)) <= MAX_SUBIDA_VERDE_BLOQUE_AMARILLO
        and float(c.get("subida_24h_dia_pct", 0.0)) <= MAX_SUBIDA_24H_BLOQUE_AMARILLO
        and float(c.get("subida_24h_dia_pct", 0.0)) >= MIN_VAR_24H_OPERABLE
    ]
    if len(cand_amarillo) < 5:
        extras_a = [
            c for c in activas_ranking
            if c not in cand_amarillo
            and c.get("estado") == "PENDIENTE"
            and float(c.get("subida_real_pct", 0.0)) <= 7.8
        ]
        cand_amarillo.extend(sorted(extras_a, key=lambda x: x.get("evolucion_resorte_pct", 0), reverse=True)[: 5 - len(cand_amarillo)])

    top_amarillo = sorted(
        cand_amarillo or activas_ranking,
        key=lambda x: (x.get("checklist_pts", 0), x.get("evolucion_resorte_pct", 0), x.get("apariciones_total", 0)),
        reverse=True,
    )[:5]

    # BLOQUE 3: ROJO (Trading Día - setup técnico intradía y máximo 2 monedas repetidas con Amarillo)
    cand_rojo = [
        c for c in activas_ranking
        if c.get("estado") == "PENDIENTE"
        and float(c.get("vol_24h_m", 0.0)) >= MIN_VOLUMEN_24H_MILLONES
        and float(c.get("subida_real_pct", 0.0)) <= MAX_SUBIDA_VERDE_BLOQUE_ROJO
        and float(c.get("subida_24h_dia_pct", 0.0)) <= MAX_SUBIDA_24H_BLOQUE_ROJO
        and float(c.get("subida_24h_dia_pct", 0.0)) >= MIN_VAR_24H_OPERABLE
    ]
    if len(cand_rojo) < 5:
        extras_r = [
            c for c in activas_ranking
            if c not in cand_rojo
            and c.get("estado") == "PENDIENTE"
            and float(c.get("subida_24h_dia_pct", 0.0)) >= MIN_VAR_24H_OPERABLE
        ]
        cand_rojo.extend(sorted(extras_r, key=lambda x: x.get("prob_rojo_pct", 0), reverse=True)[: 5 - len(cand_rojo)])

    cand_rojo_ord = sorted(
        cand_rojo,
        key=lambda x: (x.get("prob_rojo_pct", 0), x.get("score_tecnico", 0), x.get("checklist_pts", 0)),
        reverse=True,
    )
    syms_amarillo = {x.get("symbol") for x in top_amarillo}
    top_rojo = []
    solapados = 0
    for c in cand_rojo_ord:
        if c.get("symbol") in syms_amarillo:
            if solapados >= MAX_SOLAPAMIENTO_AMARILLO_ROJO:
                continue
            solapados += 1
        top_rojo.append(c)
        if len(top_rojo) == 5:
            break
    if len(top_rojo) < 5:
        for c in cand_rojo_ord:
            if c not in top_rojo:
                top_rojo.append(c)
            if len(top_rojo) == 5:
                break

    activas_ranking.sort(
        key=lambda x: (x.get("estado") == "GANADORA", x.get("checklist_pts", 0), x.get("prob_rojo_pct", 0), x.get("evolucion_resorte_pct", 0)),
        reverse=True,
    )

    # Embudo operativo cerrado para Matriz Central: Top 10 Potencial -> Top 5 Rojas Comprimidas
    top_10_potencial, top_5_operar = construir_embudo_top10_top5(activas_ranking)

    ctx["perdedoras"] = perdedoras
    ctx["ganadoras_24h"] = ganadoras_24h
    ctx["activas_ranking"] = activas_ranking
    ctx["alertas_disparo"] = alertas_disparo
    ctx["top_verde"] = top_verde
    ctx["top_amarillo"] = top_amarillo
    ctx["top_rojo"] = top_rojo
    ctx["top_10_potencial"] = top_10_potencial
    ctx["top_5_operar"] = top_5_operar
    return ctx

def paso_4_dictamen_ia(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 4/6] Generando dictamen IA y JSON contrato para Matriz Central...")
    activas = ctx.get("activas_ranking", [])
    perdedoras = ctx.get("perdedoras", [])
    ganadoras_24h = ctx.get("ganadoras_24h", [])
    top_verde = ctx.get("top_verde", [])
    top_amarillo = ctx.get("top_amarillo", [])
    top_rojo = ctx.get("top_rojo", [])
    top_10_potencial = ctx.get("top_10_potencial", [])
    top_5_operar = ctx.get("top_5_operar", [])
    top_pre = top_5_operar or top_rojo or activas[:6]

    rebotes_perd = [p["base"] for p in perdedoras if p.get("estado_perd") == "ZONA DE PISO / REBOTE"]
    caidas_libres = [p["base"] for p in perdedoras if p.get("estado_perd") == "CAÍDA LIBRE"]
    dictamen = (
        f"Top 5 Rojas Comprimidas: {', '.join(x.get('ticker', '') for x in top_5_operar) or '-'} | "
        f"Top 10 Potencial: {', '.join(x.get('ticker', '') for x in top_10_potencial[:5]) or '-'}."
    )
    if GEMINI_API_KEY and genai is not None and top_pre:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            lineas_resumen = [
                f"- {x.get('ticker')}: etapa={x.get('color_actual')}, pot={x.get('score_potencial_99', 0)}%, "
                f"prob_rojo={x.get('prob_rojo_pct', 0)}%, rsi1h={x.get('rsi_1h', 50)}, "
                f"var_24h={x.get('subida_24h_dia_pct', 0):+.2f}%"
                for x in top_pre
            ]
            prompt = (
                "Analista cuantitativo Binance Spot (Pre-Explosión Etapa 2). Resume en máximo 2 líneas qué monedas "
                "destacan en el Top 5 Rojas Comprimidas listas para operar hoy sin FOMO:\n"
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
        "total_en_registro": len(ctx["data_ganadoras"].get("registro_verdes", {})),
        "total_activas": len(activas),
        "ganadoras_hoy": len(ganadoras_24h),
        "diagnostico_ia": dictamen,
        "top_10_potencial": top_10_potencial,
        "top_5_operar": top_5_operar,
        "top_verde": top_verde,
        "top_amarillo": top_amarillo,
        "top_rojo": top_rojo,
        "top_pre_explosion": top_pre,
        "perdedoras_vigiladas": perdedoras[:7],
        "alertas_disparo_registro": ctx.get("alertas_disparo", []),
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
# 6. GENERACIÓN DE EXCEL CON PESTAÑA CONTRATO 0_TOP_OPERATIVO_MATRIZ Y HOJAS INTACTAS
# ==============================================================================
def _poblar_hoja_top_operativo_matriz(
    wb: openpyxl.Workbook,
    ctx: dict,
    ts_txt: str,
    styles: dict,
) -> None:
    """
    Crea la pestaña 0_TOP_OPERATIVO_MATRIZ:
    Entrega limpia y cerrada para Matriz Central, Jefe, Asistentes y Traders
    con el embudo Top 10 Potencial (99%) -> Top 5 Rojas Comprimidas Listas para Operar.
    """
    if "0_TOP_OPERATIVO_MATRIZ" in wb.sheetnames:
        del wb["0_TOP_OPERATIVO_MATRIZ"]

    ws = wb.create_sheet("0_TOP_OPERATIVO_MATRIZ", 0)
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
        "Rank Top 10", "Rank Top 5", "Moneda", "Etapa E1", "Estado Embudo",
        "Acción Matriz", "Potencial (%)", "Prob. Rojo (%)", "Blindaje E1 (%)",
        "Precio Entrada ($)", "Stop Sugerido (-3.5%)", "TP1 Sugerido (+8%)",
        "Var 24h (%)", "RSI 1h", "Vol Surge", "OB Ratio", "Estructura 1D", "Ventana Similitud"
    ]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = f"PRE-EXPLOSIÓN • EMBUDO TOP 10 POTENCIAL -> TOP 5 ROJAS COMPRIMIDAS ({ts_txt})"
    ws["A1"].fill, ws["A1"].font = fill_banner, font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    ws["A2"] = "Contrato limpio para Matriz Central: Filas 1-5 = Rojas Comprimidas Listas para Operar | Filas 6-10 = Vigilancia Inminente."
    ws["A2"].fill, ws["A2"].font = fill_sub, font_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.row_dimensions[4].height = 24
    for ci, h in enumerate(headers, 1):
        c = ws.cell(4, ci, h)
        c.fill, c.font, c.border = fill_hdr, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    top_10 = ctx.get("top_10_potencial", [])
    # Ordenar primero los Top 5 (1..5) y luego 6..10
    top_10_ord = sorted(top_10, key=lambda x: (x.get("rank_top5", 0) == 0, x.get("rank_top5", 99), x.get("rank_top10", 99)))

    for idx, it in enumerate(top_10_ord, 5):
        ws.row_dimensions[idx].height = 21
        es_top5 = int(it.get("rank_top5") or 0) > 0
        row_fl = fill_top5 if es_top5 else fill_top10

        ws.cell(idx, 1, int(it.get("rank_top10") or idx - 4))
        ws.cell(idx, 2, int(it.get("rank_top5") or 0) if es_top5 else "-")
        ws.cell(idx, 3, it.get("ticker"))
        ws.cell(idx, 4, it.get("color_actual", "ROJO"))
        ws.cell(idx, 5, it.get("estado_embudo", ""))
        ws.cell(idx, 6, it.get("accion_matriz_e2", ""))
        ws.cell(idx, 7, float(it.get("score_potencial_99") or 0.0))
        ws.cell(idx, 8, int(it.get("prob_rojo_pct") or 0))
        ws.cell(idx, 9, float(it.get("blindaje_e1") or 0.0))
        c_ent = ws.cell(idx, 10, float(it.get("precio_entrada_sug") or 0.0))
        c_stp = ws.cell(idx, 11, float(it.get("stop_loss_sug") or 0.0))
        c_tp1 = ws.cell(idx, 12, float(it.get("tp1_sug") or 0.0))
        c_v24 = ws.cell(idx, 13, round(float(it.get("subida_24h_dia_pct") or 0.0) / 100.0, 4))
        ws.cell(idx, 14, float(it.get("rsi_1h") or 50.0))
        ws.cell(idx, 15, float(it.get("vol_surge") or 1.0))
        ws.cell(idx, 16, float(it.get("ob_ratio_e1") or 1.0))
        ws.cell(idx, 17, it.get("estructura_1d", "Suelo / Base 1d"))
        ws.cell(idx, 18, it.get("ventana_tiempo_est", "0-2 días"))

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
        ws.column_dimensions[ltr].width = 32 if ci in (5, 6) else (20 if ci in (17, 18) else 14)

def _poblar_hoja_checklist_3_niveles(
    wb: openpyxl.Workbook,
    ctx: dict,
    ts_txt: str,
    styles: dict,
) -> None:
    if "7_CHECKLIST_POTENCIAL" in wb.sheetnames:
        del wb["7_CHECKLIST_POTENCIAL"]

    ws = wb.create_sheet("7_CHECKLIST_POTENCIAL")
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

    ws.merge_cells("A1:Q1")
    ws["A1"] = f"CHECKLIST DE POTENCIAL EN 3 NIVELES • UMBRAL REBOTE {CHECKLIST_MIN_PROB_REBOTE:.2f} ({ts_txt})"
    ws["A1"].fill, ws["A1"].font = fill_banner, font_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:Q2")
    ws["A2"] = (
        "4/4 = 🥇 PRIORIDAD ALTA | 3/4 = 👀 RADAR / VIGILAR | <=2/4 = ⛔ DESCARTAR / ESPERA. "
        "Editá C4, E4, G4, I4 para recalcular."
    )
    ws["A2"].fill, ws["A2"].font = fill_sub, font_sub
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    param_labels = [
        (1, "UMBRALES:"),
        (2, "Mín. Apariciones:"),
        (4, "Mín. Prob. Rebote:"),
        (6, "Exigir Escaló SÍ:"),
        (8, "Exigir No Agotada:"),
    ]
    for col_i, txt in param_labels:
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
    df_cat_resp = base_excel.get("catalogo_respaldo", pd.DataFrame())
    reg = ctx.get("data_ganadoras", {}).get("registro_verdes", {})

    filas = []
    vistos = set()

    df_fuente = df_traz if not df_traz.empty else df_cat_resp
    if not df_fuente.empty and "Moneda" in df_fuente.columns:
        for _, row in df_fuente.iterrows():
            tk = str(row.get("Moneda") or "").strip().upper()
            if not tk or tk == "NAN" or tk in vistos:
                continue
            vistos.add(tk)
            sym = f"{tk}USDT"
            reg_it = reg.get(sym, {})
            ap_v = max(
                int(pd.to_numeric(row.get("Apariciones"), errors="coerce") or 0),
                int(reg_it.get("apariciones_total") or 0),
            )
            gan_h = max(
                int(pd.to_numeric(row.get("Ganadoras"), errors="coerce") or 0),
                int(reg_it.get("ganadoras_hist") or 0),
            )
            esc_v = str(reg_it.get("escalo_color") or row.get("Escaló Color") or "")
            if esc_v.upper() == "NAN" or "(AUTO)" in esc_v.upper():
                esc_v = ""
            est_v = str(reg_it.get("estructura_actual") or row.get("Estructura Actual") or "LATERALIZANDO EN PISO")
            if est_v.upper() == "NAN":
                est_v = "LATERALIZANDO EN PISO"
            col_v = str(reg_it.get("color_actual") or row.get("Color Actual") or "VERDE")
            if col_v.upper() == "NAN":
                col_v = "VERDE"

            reb_raw = pd.to_numeric(row.get("Prob. Rebote %"), errors="coerce")
            if reg_it.get("prob_rebote_pct") is not None:
                reb_v = float(reg_it.get("prob_rebote_pct"))
            elif pd.notna(reb_raw) and float(reb_raw) != 0.5:
                reb_v = float(reb_raw)
            else:
                reb_v = _estimar_prob_rebote_real(ap_v, gan_h, 0.30, est_v, esc_v)

            if not esc_v and ap_v >= CHECKLIST_MIN_APARICIONES and (gan_h >= 1 or bool(reg_it.get("es_oro"))):
                esc_v = "🚀 SÍ (Base→Resorte)"

            est_vivo = str(reg_it.get("estado") or "NO EN CORTE")
            sub_v = reg_it.get("subida_real_pct")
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
                "sub_v": (float(sub_v) / 100.0) if sub_v is not None else None,
                "v24_v": (float(v24_v) / 100.0) if v24_v is not None else None,
            })

    for sym, reg_it in reg.items():
        tk = str(reg_it.get("ticker") or sym.replace("USDT", "")).strip().upper()
        if not tk or tk in vistos:
            continue
        vistos.add(tk)
        ap_v = int(reg_it.get("apariciones_total") or 1)
        gan_h = int(reg_it.get("ganadoras_hist") or 0)
        reb_v = float(reg_it.get("prob_rebote_pct") or _estimar_prob_rebote_real(ap_v, gan_h, 0.30, "LATERALIZANDO EN PISO", ""))
        esc_v = str(reg_it.get("escalo_color") or "")
        if not esc_v and ap_v >= CHECKLIST_MIN_APARICIONES and (gan_h >= 1 or bool(reg_it.get("es_oro"))):
            esc_v = "🚀 SÍ (Base→Resorte)"
        est_v = str(reg_it.get("estructura_actual") or "LATERALIZANDO EN PISO")
        col_v = str(reg_it.get("color_actual") or "VERDE")
        est_vivo = str(reg_it.get("estado") or "PENDIENTE")
        sub_v = reg_it.get("subida_real_pct")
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
            "sub_v": (float(sub_v) / 100.0) if sub_v is not None else None,
            "v24_v": (float(v24_v) / 100.0) if v24_v is not None else None,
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
    for coord, fl in [
        ("K4", fill_card),
        ("L4", fill_alta),
        ("M4", fill_card),
        ("N4", fill_radar),
        ("P4", fill_card),
        ("Q4", fill_no),
    ]:
        ws[coord].fill = fl
        ws[coord].font = font_bold
        ws[coord].border = border
        ws[coord].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 22

    headers = [
        "Rank", "Moneda", "Apariciones", "Prob. Rebote %", "Escaló Color",
        "Estructura Actual", "Color Actual", "Ganadoras Hist.", "Filtros OK (0-4)",
        "Nivel / Catalogación", "Ref. Subida y Ventana", "F1: Aparic.",
        "F2: Rebote", "F3-F4: Esc. & Est.", "Estado Registro",
        "Sub. Desde Verde", "Var 24h"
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
        f_es = f'=IF($G$4="SÍ",IF(ISNUMBER(SEARCH("SÍ",E{r})),1,0),1)'
        f_st = f'=IF($I$4="SÍ",IF(ISNUMBER(SEARCH("AGOTADA",F{r})),0,1),1)'

        ws.cell(r, 9, f"=L{r}+M{r}+N{r}")
        ws.cell(r, 10, f'=IF(I{r}=4,"🥇 PRIORIDAD ALTA (4/4)",IF(I{r}=3,"👀 RADAR / VIGILAR (3/4)","⛔ DESCARTAR / ESPERA"))')
        ws.cell(r, 11, f_row["ref"])
        ws.cell(r, 12, f_ap)
        ws.cell(r, 13, f_rb)
        ws.cell(r, 14, f"={f_es[1:]}+{f_st[1:]}")
        ws.cell(r, 15, est_vivo)
        c_sv = ws.cell(r, 16, f_row["sub_v"])
        c_24 = ws.cell(r, 17, f_row["v24_v"])

        c_rb.number_format = "0.00"
        if c_sv.value is not None:
            c_sv.number_format = "+0.00%;-0.00%;0.00%"
        if c_24.value is not None:
            c_24.number_format = "+0.00%;-0.00%;0.00%"

        for ci in range(1, 18):
            cell = ws.cell(r, ci)
            cell.border = border
            cell.font = font_bold if ci in (2, 8, 9, 10, 15) else font_body
            if ci in (1, 3, 4, 8, 9, 12, 13, 14, 15, 16, 17):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            if ci == 10:
                cell.fill = row_fl
            if ci == 15 and est_vivo == "GANADORA":
                cell.fill = fill_win

    ws.freeze_panes = "C8"
    if filas:
        ws.auto_filter.ref = f"A7:Q{end_r}"

    for ci in range(1, 18):
        col_ltr = get_column_letter(ci)
        ws.column_dimensions[col_ltr].width = 28 if ci in (6, 10, 11) else (16 if ci in (2, 5, 7, 8, 15) else 13)

def paso_5_actualizar_excel(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 5/6] Generando Excel ejecutivo con contrato Top 10 -> Top 5 y hojas intactas...")
    base_excel = ctx.get("base_excel", {})
    ruta_base = base_excel.get("ruta_base", "")
    ts_txt = _extraer_dt_art(ctx).strftime("%Y-%m-%d %H:%M ART")

    if ruta_base and os.path.exists(ruta_base):
        wb = openpyxl.load_workbook(ruta_base)
    else:
        wb = openpyxl.Workbook()
        if wb.active and wb.active.title == "Sheet":
            del wb["Sheet"]

    fill_banner = PatternFill("solid", fgColor="0F172A")
    fill_sub = PatternFill("solid", fgColor="F1F5F9")
    fill_hdr = PatternFill("solid", fgColor="1E293B")
    fill_verde = PatternFill("solid", fgColor="DCFCE7")
    fill_amarillo = PatternFill("solid", fgColor="FEF3C7")
    fill_rojo = PatternFill("solid", fgColor="FEE2E2")
    fill_win = PatternFill("solid", fgColor="DBEAFE")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")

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

    for hn in ["0_TOP_OPERATIVO_MATRIZ", "7_RESUMEN_VER_AMA_ROJ", "7_CHECKLIST_POTENCIAL", "8_CORTE_NUEVO_CRUZADO", "9_PERDEDORAS_NUEVO"]:
        if hn in wb.sheetnames:
            del wb[hn]

    # --------------------------------------------------------------------------
    # HOJA 0: CONTRATO OPERATIVO TOP 10 -> TOP 5 PARA MATRIZ CENTRAL
    # --------------------------------------------------------------------------
    _poblar_hoja_top_operativo_matriz(wb, ctx, ts_txt, styles)

    # --------------------------------------------------------------------------
    # HOJA 7: PANEL VISUAL VERDE / AMARILLO / ROJO + GRÁFICOS NATIVOS EXCEL
    # --------------------------------------------------------------------------
    ws7 = wb.create_sheet("7_RESUMEN_VER_AMA_ROJ")
    ws7.views.sheetView[0].showGridLines = True
    headers_7 = [
        "Bloque", "Rank", "Moneda", "Origen", "Precio Actual ($)",
        "Desde Verde (%)", "Var 24h (%)", "Score / Prob. (%)", "Catálogo Histórico"
    ]
    _preparar_banner(
        ws7,
        f"PRE-EXPLOSIÓN • PANEL VISUAL VERDE / AMARILLO / ROJO ({ts_txt})",
        "Selección filtrada sin FOMO acoplada al historial completo. Incluye gráficos de Score y Conversión por Color.",
        len(headers_7),
    )
    _estilo_encabezado(ws7, 4, headers_7)

    r_idx = 5
    for bloque_nom, lista_b, campo_pct, fila_fill in [
        ("🟢 VERDE (Cazador)", ctx.get("top_verde", []), "prioridad_verde_pct", fill_verde),
        ("🟡 AMARILLO (Resorte)", ctx.get("top_amarillo", []), "evolucion_resorte_pct", fill_amarillo),
        ("🔴 ROJO (Trading Día)", ctx.get("top_rojo", []), "prob_rojo_pct", fill_rojo),
    ]:
        for rk, it in enumerate(lista_b[:5], 1):
            ws7.row_dimensions[r_idx].height = 20
            ws7.cell(r_idx, 1, bloque_nom)
            ws7.cell(r_idx, 2, rk)
            ws7.cell(r_idx, 3, it.get("ticker"))
            ws7.cell(r_idx, 4, "CAZADOR_NUEVO" if it.get("reciente_cazador") else str(it.get("origen") or "HISTORICO"))
            c_p = ws7.cell(r_idx, 5, float(it.get("precio_actual") or 0.0))
            c_sv = ws7.cell(r_idx, 6, round(float(it.get("subida_real_pct") or 0.0) / 100.0, 4))
            c_v24 = ws7.cell(r_idx, 7, round(float(it.get("subida_24h_dia_pct") or 0.0) / 100.0, 4))
            ws7.cell(r_idx, 8, int(it.get(campo_pct) or 0))
            ws7.cell(r_idx, 9, it.get("catalogo_historico", ""))
            c_p.number_format = "$#,##0.00000"
            c_sv.number_format = "+0.00%;-0.00%;0.00%"
            c_v24.number_format = "+0.00%;-0.00%;0.00%"
            for ci in range(1, 10):
                cell = ws7.cell(r_idx, ci)
                cell.fill = fila_fill
                cell.font = font_bold if ci in (1, 3, 8) else font_body
                cell.border = border
                if ci in (2, 4, 8):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            r_idx += 1

    r_tab = r_idx + 2
    _estilo_encabezado(ws7, r_tab, ["Color Semáforo", "Monedas Únicas", "Con Cierre Ganador", "Efectividad Real %"])
    resumen_colores = [
        ("🟢 VERDE (Entrada)", 299, 83, 0.278),
        ("🟡 AMARILLO (Resorte)", 192, 50, 0.260),
        ("🔴 ROJO (Disparo)", 230, 78, 0.339),
    ]
    for offset, (lbl_c, m_uni, m_win, ef_r) in enumerate(resumen_colores, 1):
        rr = r_tab + offset
        ws7.cell(rr, 1, lbl_c)
        ws7.cell(rr, 2, m_uni)
        ws7.cell(rr, 3, m_win)
        c_ef = ws7.cell(rr, 4, ef_r)
        c_ef.number_format = "0.0%"
        for ci in range(1, 5):
            ws7.cell(rr, ci).font = font_body
            ws7.cell(rr, ci).border = border

    if r_idx > 5:
        ch1 = BarChart()
        ch1.type = "col"
        ch1.style = 10
        ch1.title = "Score / Probabilidad (%) por Moneda (Verde / Amarillo / Rojo)"
        ch1.y_axis.title = "Score (%)"
        ch1.x_axis.title = "Moneda"
        data_ref1 = Reference(ws7, min_col=8, min_row=4, max_row=r_idx - 1)
        cats_ref1 = Reference(ws7, min_col=3, min_row=5, max_row=r_idx - 1)
        ch1.add_data(data_ref1, titles_from_data=True)
        ch1.set_categories(cats_ref1)
        ch1.legend = None
        ch1.width = 18
        ch1.height = 9
        ws7.add_chart(ch1, "K4")

    ch2 = BarChart()
    ch2.type = "col"
    ch2.grouping = "clustered"
    ch2.style = 11
    ch2.title = "Conversión Histórica por Color (Monedas Únicas vs Ganadoras)"
    data_ref2 = Reference(ws7, min_col=2, max_col=3, min_row=r_tab, max_row=r_tab + 3)
    cats_ref2 = Reference(ws7, min_col=1, min_row=r_tab + 1, max_row=r_tab + 3)
    ch2.add_data(data_ref2, titles_from_data=True)
    ch2.set_categories(cats_ref2)
    ch2.width = 18
    ch2.height = 8.5
    ws7.add_chart(ch2, "K21")
    ws7.freeze_panes = "A5"

    # --------------------------------------------------------------------------
    # HOJA 7B: CHECKLIST DE POTENCIAL EN 3 NIVELES
    # --------------------------------------------------------------------------
    _poblar_hoja_checklist_3_niveles(wb, ctx, ts_txt, styles)

    # --------------------------------------------------------------------------
    # HOJA 8: UNIVERSO ACTIVO CRUZADO CON COLORES, AUTOFILTRO Y PANEL FIJO
    # --------------------------------------------------------------------------
    ws8 = wb.create_sheet("8_CORTE_NUEVO_CRUZADO")
    headers_8 = [
        "Ticker", "Origen", "Fecha Verde", "Estado", "Precio Verde ($)", "Precio Actual ($)",
        "Subida Desde Verde (%)", "Var 24h (%)", "RSI 1h", "Vol Surge", "Apariciones", "Oct", "Nov",
        "Ganadoras Hist.", "Escaló Color", "Prioridad Verde (%)",
        "Evolución Resorte (%)", "Prob. Rojo (%)", "Catálogo Histórico"
    ]
    _preparar_banner(
        ws8,
        f"UNIVERSO ACTIVO PRE-EXPLOSIÓN CRUZADO CON HISTORIAL ({ts_txt})",
        "Cruce completo entre señales vivas de Cazador Táctico y la base histórica de monedas.",
        len(headers_8),
    )
    _estilo_encabezado(ws8, 4, headers_8)

    activas_list = ctx.get("activas_ranking", [])[:200]
    for idx, it in enumerate(activas_list, 5):
        ws8.row_dimensions[idx].height = 19
        est_str = str(it.get("estado") or "")
        row_fill = fill_win if est_str == "GANADORA" else (fill_zebra if idx % 2 == 0 else PatternFill(fill_type=None))

        ws8.cell(idx, 1, it.get("ticker"))
        ws8.cell(idx, 2, "CAZADOR_NUEVO" if it.get("reciente_cazador") else str(it.get("origen") or "HISTORICO"))
        ws8.cell(idx, 3, it.get("fecha_verde"))
        ws8.cell(idx, 4, est_str)
        c_pi = ws8.cell(idx, 5, float(it.get("precio_verde") or 0.0))
        c_pa = ws8.cell(idx, 6, float(it.get("precio_actual") or 0.0))
        c_sub = ws8.cell(idx, 7, round(float(it.get("subida_real_pct") or 0.0) / 100.0, 4))
        c_24 = ws8.cell(idx, 8, round(float(it.get("subida_24h_dia_pct") or 0.0) / 100.0, 4))
        ws8.cell(idx, 9, float(it.get("rsi_1h") or 50.0))
        ws8.cell(idx, 10, float(it.get("vol_surge") or 1.0))
        ws8.cell(idx, 11, int(it.get("apariciones_total") or 1))
        ws8.cell(idx, 12, int(it.get("oct_senales") or 0))
        ws8.cell(idx, 13, int(it.get("nov_senales") or 0))
        ws8.cell(idx, 14, int(it.get("ganadoras_hist") or 0))
        ws8.cell(idx, 15, it.get("escalo_color", ""))
        ws8.cell(idx, 16, int(it.get("prioridad_verde_pct") or 50))
        ws8.cell(idx, 17, int(it.get("evolucion_resorte_pct") or 50))
        ws8.cell(idx, 18, int(it.get("prob_rojo_pct") or 50))
        ws8.cell(idx, 19, it.get("catalogo_historico", ""))

        c_pi.number_format = "$#,##0.00000"
        c_pa.number_format = "$#,##0.00000"
        c_sub.number_format = "+0.00%;-0.00%;0.00%"
        c_24.number_format = "+0.00%;-0.00%;0.00%"
        for ci in range(1, 20):
            cell = ws8.cell(idx, ci)
            if row_fill.fill_type:
                cell.fill = row_fill
            cell.font = font_bold if ci == 1 else font_body
            cell.border = border

    ws8.freeze_panes = "B5"
    if activas_list:
        ws8.auto_filter.ref = f"A4:S{4 + len(activas_list)}"

    # --------------------------------------------------------------------------
    # HOJA 9: PERDEDORAS 24H CON COLORES DE RIESGO / REBOTE
    # --------------------------------------------------------------------------
    ws9 = wb.create_sheet("9_PERDEDORAS_NUEVO")
    headers_9 = ["Ticker", "Precio Actual ($)", "Var 24h (%)", "Pos. Rango 24h (%)", "Clasificación", "Volumen Total ($)"]
    _preparar_banner(
        ws9,
        f"RADAR DE PERDEDORAS 24H • FILTRO ANTI-CAÍDA LIBRE ({ts_txt})",
        "Clasifica retrocesos sanos en piso frente a caídas libres que invalidan entradas.",
        len(headers_9),
    )
    _estilo_encabezado(ws9, 4, headers_9)

    for idx, p in enumerate(ctx.get("perdedoras", []), 5):
        ws9.row_dimensions[idx].height = 20
        clasif = str(p.get("estado_perd") or "")
        p_fill = fill_rojo if "CAÍDA LIBRE" in clasif else (fill_verde if "REBOTE" in clasif else fill_amarillo)
        ws9.cell(idx, 1, p.get("base"))
        c_p = ws9.cell(idx, 2, float(p.get("precio_f") or 0.0))
        c_v = ws9.cell(idx, 3, round(float(p.get("pct_24h") or 0.0) / 100.0, 4))
        c_r = ws9.cell(idx, 4, round(float(p.get("pos_rango_24h") or 0.5), 4))
        ws9.cell(idx, 5, clasif)
        c_vol = ws9.cell(idx, 6, float(p.get("vol_total") or 0.0))
        c_p.number_format = "$#,##0.00000"
        c_v.number_format = "+0.00%;-0.00%;0.00%"
        c_r.number_format = "0.0%"
        c_vol.number_format = "$#,##0"
        for ci in range(1, 7):
            cell = ws9.cell(idx, ci)
            cell.fill = p_fill
            cell.font = font_bold if ci in (1, 5) else font_body
            cell.border = border

    ws9.freeze_panes = "A5"

    for ws in [ws7, ws8, ws9]:
        for col in ws.columns:
            col_idx = col[0].column
            letter = get_column_letter(col_idx)
            ws.column_dimensions[letter].width = 24 if col_idx in (1, 9, 19) else 16

    wb.save(EXCEL_PRE_FILE)

    for dup in base_excel.get("otros_archivos_duplicados", []):
        try:
            if os.path.exists(dup) and os.path.abspath(dup) != os.path.abspath(EXCEL_PRE_FILE):
                os.remove(dup)
                log.info(f"Archivo duplicado limpiado: '{dup}'")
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
    lineas = [f"{titulo}\n"]
    if not items:
        lineas.append("• <i>Sin monedas en este bloque en este ciclo.</i>\n")
        return "\n".join(lineas)
    for idx, it in enumerate(items[:5], 1):
        tk = html.escape(str(it.get("ticker", "")))
        p_txt = formatear_precio(it.get("precio_actual"))
        pct_val = int(it.get(campo_pct, 0))
        sub_v = float(it.get("subida_real_pct", 0.0))
        v24 = float(it.get("subida_24h_dia_pct", 0.0))
        cat = html.escape(str(it.get("catalogo_historico", "")))
        u_tr = f"https://www.binance.com/es/trade/{tk}_USDT"
        extra_tec = ""
        if incluir_tec:
            rsi_v = float(it.get("rsi_1h", 50.0))
            vs_v = float(it.get("vol_surge", 1.0))
            extra_tec = f" | RSI1h {rsi_v:.0f} · Vol x{vs_v:.1f}"
        lineas.append(
            f"{idx}. <b>{tk}</b> | {etiqueta_pct}: <b>{pct_val}%</b> | "
            f"<code>{p_txt}</code> (Verde {sub_v:+.1f}% | 24h {v24:+.1f}%{extra_tec}) • <a href=\"{u_tr}\">Spot</a>\n"
            f"   <i>{cat}</i>"
        )
    return "\n".join(lineas) + "\n"

def paso_6_notificar_telegram(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        log.error("Sin datos de mercado de Binance; se omite notificación.")
        return ctx
    log.info("[PASO 6/6] Enviando bloques ordenados y Excel ejecutivo a Telegram...")
    dt_art = _extraer_dt_art(ctx)
    reporte = ctx.get("reporte_pre", {})
    ts_txt = dt_art.strftime("%Y-%m-%d %H:%M ART")

    msg_verde = _formatear_bloque_lista(
        f"🟢 <b>PRE-EXPLOSIÓN (1/3) • VERDE CAZADOR (TOP 5)</b>\n🗓️ <code>{ts_txt}</code>",
        ctx.get("top_verde", []),
        "prioridad_verde_pct",
        "Prioridad",
        incluir_tec=False,
    )
    msg_amarillo = _formatear_bloque_lista(
        f"🟡 <b>PRE-EXPLOSIÓN (2/3) • EVOLUCIÓN RESORTE (TOP 5)</b>\n🗓️ <code>{ts_txt}</code>",
        ctx.get("top_amarillo", []),
        "evolucion_resorte_pct",
        "Resorte",
        incluir_tec=False,
    )
    msg_rojo = _formatear_bloque_lista(
        f"🔴 <b>PRE-EXPLOSIÓN (3/3) • TOP 5 ROJAS COMPRIMIDAS (OPERAR)</b>\n🗓️ <code>{ts_txt}</code>",
        ctx.get("top_5_operar") or ctx.get("top_rojo", []),
        "prob_rojo_pct",
        "Prob.",
        incluir_tec=True,
    ) + f"\n<i>{html.escape(reporte.get('diagnostico_ia', ''))}</i>"

    _enviar_telegram(msg_verde)
    _enviar_telegram(msg_amarillo)
    _enviar_telegram(msg_rojo)

    excel_path = ctx.get("excel_pre_path") or EXCEL_PRE_FILE
    _enviar_documento_telegram(
        excel_path,
        f"📎 <b>{html.escape(EXCEL_PRE_FILE)}</b>\n🔄 Corte: <code>{ts_txt}</code> | "
        f"Incluye pestaña <code>0_TOP_OPERATIVO_MATRIZ</code> (Top 10 Potencial -> Top 5 Rojas Comprimidas)."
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
    log.info(f"Iniciando cadena bot_pre_explosion ({dt_art.strftime('%Y-%m-%d %H:%M:%S')} ART)...")
    pipeline = [
        paso_1_hidratar_registro,
        paso_2_obtener_mercado,
        paso_3_evaluar_verdes_y_perdedoras,
        paso_4_dictamen_ia,
        paso_5_actualizar_excel,
        paso_6_notificar_telegram,
    ]
    ejecutar_cadena(pipeline, dt_art)
    log.info("Cadena bot_pre_explosion finalizada correctamente.")

if __name__ == "__main__":
    main()
