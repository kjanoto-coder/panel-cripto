#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETAPA 1 • CAZADOR TÁCTICO V7.8.1 UNIFICADO (LIBRO ÚNICO DEFINITIVO DE 7 HOJAS)
"""

import os
import re
import json
import math
import time
import zipfile
import shutil
import tempfile
import xml.etree.ElementTree as ET
from datetime import datetime, date, timezone, timedelta
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from requests.adapters import HTTPAdapter
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ==============================================================================
# CONFIGURACIÓN GLOBAL • CAZADOR TÁCTICO V7.8.1
# ==============================================================================
VERSION_BOT = "V7.8.1"
TZ_ART = timezone(timedelta(hours=-3))

TOPIC_TACTICO_OBJETIVO = 4
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TOPIC_ID_TACTICO = (os.getenv("TOPIC_ID_TACTICO") or str(TOPIC_TACTICO_OBJETIVO)).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()

ARCHIVO_EXCEL_UNICO = "HISTORICO_CAZADOR_TACTICO.xlsx"
ARCHIVOS_EXCEL_HEREDADOS = (
    "HISTORICO_CAZADOR_TACTICO_BACKUP.xlsx",
    "CAZADOR_TACTICO_MAESTRO_UNIFICADO.xlsx",
)

ARCHIVO_HISTORIAL_PERLAS = "historial_perlas.json"
ARCHIVO_HISTORIAL_GANADORAS = "historial_ganadoras.json"
ARCHIVO_REPORTE_JSON = "reporte_ia_tactico.json"

MAX_PRECIO_UNITARIO = 100.0
DIAS_SEGUIMIENTO_OBLIGATORIO = 30
UMBRAL_PROB_GRADUACION = 90.0
STOP_OPTIMO_CALIBRADO = -0.035
OBJETIVO_GANADORA_PCT = 0.10
UMBRAL_REBOTE_PCT = 0.08

BINANCE_HOSTS = (
    "data-api.binance.vision",
    "api.binance.com",
    "api3.binance.com",
)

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
    ("3⭐⭐⭐ ROJO CERTIFICADO", 780, 329, 0.4422, 0.0937, 0.0000, -0.035),
    ("2⭐⭐ AMARILLO",          246,  89, 0.4660, 0.0858, -0.0065, -0.035),
    ("1⭐ VERDE",               446, 223, 0.5247, 0.1277, -0.0025, -0.035),
    ("Suelo / Base 1d",         292, 105, 0.4626, 0.0691, 0.0000, -0.035),
    ("Recuperación 1d",          13,   3, 0.2727, 0.0365, 0.0000, -0.035),
    ("Tramo Alto 1d",            16,   7, 0.7778, 0.1185, 0.0000, -0.035),
]

ESTADOS_AUDITORIA_TABLA2 = [
    "AVANCE_MODERADO (+4% a +8%)",
    "EN_CURSO_RADAR",
    "EN_MADURACION (<=3d)",
    "EN_SEGUIMIENTO_30D (Día 0/30)",
    "EN_SEGUIMIENTO_30D (Día 1/30)",
    "EN_SEGUIMIENTO_30D (Día 2/30)",
    "EN_SEGUIMIENTO_30D (Día 3/30)",
    "EN_SEGUIMIENTO_30D (Día 4/30)",
    "EN_SEGUIMIENTO_30D (Día 5/30)",
    "EN_SEGUIMIENTO_30D (Día 6/30)",
    "EN_SEGUIMIENTO_30D (Día 7/30)",
    "EN_SEGUIMIENTO_30D (Día 8/30)",
    "GANADORA_OBJETIVO (>=+10%)",
    "HISTORICO_TELEGRAM",
    "INVALIDADA (<-7%)",
    "LATERAL_SIN_IMPULSO",
    "REBOTE_EXITOSO (>=+8%)",
]

MESES_ES = {
    "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
    "05": "Mayo", "06": "Junio", "07": "Julio", "08": "Agosto",
    "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre"
}


def _crear_sesion_http() -> requests.Session:
    s = requests.Session()
    adapter = HTTPAdapter(pool_connections=40, pool_maxsize=40, max_retries=0)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({"User-Agent": f"CazadorTactico/{VERSION_BOT}"})
    return s


HTTP_SESSION = _crear_sesion_http()


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def log(msg: str):
    print(f"[{ahora_art().strftime('%H:%M:%S')}] {msg}", flush=True)


def _a_float(val, default=0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    try:
        if isinstance(val, str):
            s = val.replace("%", "").replace("$", "").strip()
            if not s:
                return float(default)
            if "," in s and "." in s:
                s = s.replace(".", "").replace(",", ".") if s.rfind(",") > s.rfind(".") else s.replace(",", "")
            elif "," in s:
                s = s.replace(",", ".")
            val = s
        num = float(val)
        return float(default) if (math.isnan(num) or math.isinf(num)) else num
    except Exception:
        return float(default)


def _normalizar_fecha_celda(val, fallback: str = "") -> str:
    if val is None:
        return str(fallback or "")[:10]
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if 30000 <= float(val) <= 80000:
            return (datetime(1899, 12, 30) + timedelta(days=float(val))).strftime("%Y-%m-%d")
        return str(fallback or "")[:10]
    s = str(val).strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}", s):
        return s[:10]
    m_lat = re.match(r"^(\d{2})/(\d{2})/(\d{4})", s)
    if m_lat:
        return f"{m_lat.group(3)}-{m_lat.group(2)}-{m_lat.group(1)}"
    return str(fallback or "")[:10]


def _formatear_nombre_mes(periodo: str) -> str:
    per = str(periodo or "")[:7]
    if "-" in per:
        anio, mes_cod = per.split("-", 1)
        return f"{MESES_ES.get(mes_cod.zfill(2), mes_cod)} {anio}"
    return per


def es_moneda_valida_en_vivo(base_asset: str, precio: float) -> bool:
    base = (base_asset or "").upper().strip()
    if not base or base in STABLECOINS_EXCLUIDAS or base in SINTETICOS_EXCLUIDAS:
        return False
    if any(base.endswith(suf) and len(base) > len(suf) + 1 for suf in SUFIJOS_APALANCADOS):
        return False
    if precio <= 0 or precio > MAX_PRECIO_UNITARIO or (0.985 <= precio <= 1.015):
        return False
    return True


def es_moneda_historica_valida(base_asset: str) -> bool:
    base = (base_asset or "").upper().strip()
    if not base or base in STABLECOINS_EXCLUIDAS or base in SINTETICOS_EXCLUIDAS:
        return False
    return not any(base.endswith(suf) and len(base) > len(suf) + 1 for suf in SUFIJOS_APALANCADOS)


def binance_get(endpoint: str, params=None, timeout=4):
    for host in BINANCE_HOSTS:
        try:
            r = HTTP_SESSION.get(f"https://{host}{endpoint}", params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
            if r.status_code in (418, 429):
                time.sleep(0.25)
        except Exception:
            continue
    return None


def obtener_precio_historico_binance_1d(moneda: str, fecha_str: str) -> float:
    try:
        dt = datetime.strptime(str(fecha_str)[:10], "%Y-%m-%d").replace(tzinfo=timezone.utc)
        start_ms = int(dt.timestamp() * 1000)
        klines = binance_get(
            "/api/v3/klines",
            {"symbol": f"{moneda}USDT", "interval": "1d", "startTime": start_ms, "endTime": start_ms + 86400000, "limit": 1},
            timeout=4,
        )
        if isinstance(klines, list) and klines:
            p_open = _a_float(klines[0][1], 0.0)
            return p_open if p_open > 0 else _a_float(klines[0][4], 0.0)
    except Exception:
        pass
    return 0.0


def auditar_velas_historicas_monedas(monedas: list, max_workers: int = 16) -> dict:
    monedas_unicas = sorted({m for m in monedas if m and es_moneda_historica_valida(m)})
    if not monedas_unicas:
        return {}

    def _fetch(mon: str):
        klines = binance_get("/api/v3/klines", {"symbol": f"{mon}USDT", "interval": "1d", "limit": 32}, timeout=4)
        if not isinstance(klines, list) or not klines:
            return mon, None
        velas = []
        for k in klines:
            try:
                velas.append({
                    "fecha": datetime.fromtimestamp(int(k[0]) / 1000.0, tz=timezone.utc).strftime("%Y-%m-%d"),
                    "open_ms": int(k[0]),
                    "open": float(k[1]),
                    "high": float(k[2]),
                    "low": float(k[3]),
                    "close": float(k[4]),
                })
            except Exception:
                continue
        return mon, velas if velas else None

    resultado = {}
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        for fut in as_completed([executor.submit(_fetch, m) for m in monedas_unicas]):
            try:
                mon, velas = fut.result()
                if velas:
                    resultado[mon] = velas
            except Exception:
                continue
    return resultado


def cargar_json(ruta: str, default):
    if os.path.exists(ruta):
        try:
            with open(ruta, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return default


def guardar_json(ruta: str, data):
    tmp_ruta = f"{ruta}.tmp"
    with open(tmp_ruta, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_ruta, ruta)


def _normalizar_catalogacion(exp: dict) -> str:
    if not isinstance(exp, dict):
        return "VERDE"
    s = str(exp.get("catalogacion") or exp.get("etapa") or exp.get("fase") or exp.get("semaforo") or "VERDE").strip().upper()
    if "ROJ" in s or "3⭐" in s:
        return "ROJA"
    if "AMARILL" in s or "2⭐" in s:
        return "AMARILLA"
    return "VERDE"


def _etapa_radar_masculina(cat: str) -> str:
    c = str(cat or "VERDE").upper().strip()
    return "ROJO" if "ROJ" in c else ("AMARILLO" if "AMARILL" in c else "VERDE")


def _normalizar_prob_ia(exp: dict) -> float:
    if not isinstance(exp, dict):
        return 50.0
    for clave in ("prob_ia", "probabilidad_ia", "blindaje_pct", "score_ia", "probabilidad"):
        if clave in exp and exp[clave] is not None:
            v = _a_float(exp[clave], default=-1.0)
            if v >= 0.0:
                return round(v * 100.0 if 0.0 < v <= 1.0 else v, 1)
    return 50.0


def _normalizar_ficha(mon_clave: str, exp: dict, fecha_default: str) -> dict:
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
        "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO" if graduada
        else ("SEGUIMIENTO_SEMANAL | ROJO_FILTRO_90" if cat == "ROJA"
              else ("SEGUIMIENTO_SEMANAL | AMARILLO_MADURACION" if cat == "AMARILLA" else "SEGUIMIENTO_SEMANAL | VERDE_SIEMBRA"))
    )
    dictamen_default = (
        f"🛡️ Graduada a Pre-Explosión Verde ({etapa_blindaje} • Prob {prob:.1f}% >= 90% • Día {dias_radar}/30)" if graduada
        else f"⏳ {_etapa_radar_masculina(cat).title()} en Limpieza ({etapa_blindaje} • Prob {prob:.1f}% < 90% • Día {dias_radar}/30)"
    )

    f_ini_norm = _normalizar_fecha_celda(exp.get("fecha_inicio") or exp.get("fecha_det"), fecha_default)
    f_grad_norm = _normalizar_fecha_celda(exp.get("fecha_graduacion") or (f_ini_norm if graduada else ""), f_ini_norm if graduada else "")

    exp.update({
        "moneda": mon,
        "fecha_inicio": f_ini_norm,
        "fecha_graduacion": f_grad_norm,
        "precio_inicio": p_ini,
        "precio_graduacion": _a_float(exp.get("precio_graduacion"), default=p_ini),
        "precio_actual": p_act,
        "precio_max": p_max,
        "dias_radar": dias_radar,
        "prob_ia": prob,
        "catalogacion": cat,
        "etapa_blindaje": etapa_blindaje,
        "estructura_1d": str(exp.get("estructura_1d") or "1d"),
        "fib_30d": _a_float(exp.get("fib_30d"), default=0.5),
        "compresion_4h": _a_float(exp.get("compresion_4h"), default=1.0),
        "rsi_1h": _a_float(exp.get("rsi_1h"), default=50.0),
        "vol_ratio_1h": _a_float(exp.get("vol_ratio_1h"), default=1.0),
        "ob_ratio": _a_float(exp.get("ob_ratio"), default=1.0),
        "ventana": str(exp.get("ventana") or "2-4 días"),
        "graduada": graduada,
        "avance_seq": _a_float(exp.get("avance_seq"), default=((p_act - p_ini) / p_ini if p_ini > 0 else 0.0)),
        "accion_matriz": str(exp.get("accion_matriz") or accion_default),
        "dictamen": str(exp.get("dictamen") or dictamen_default),
        "etapas_vistas": exp.get("etapas_vistas") if isinstance(exp.get("etapas_vistas"), list) else [cat],
        "motivo": str(exp.get("motivo") or "Seguimiento multi-TF"),
    })
    return exp


def cargar_y_blindar_historial_perlas(fecha_default: str) -> dict:
    raw = cargar_json(ARCHIVO_HISTORIAL_PERLAS, {})
    if not isinstance(raw, dict):
        raw = {}
    activas_out, graduadas_out = {}, {}

    def _procesar(items, forzar_grad=False):
        iterable = items.items() if isinstance(items, dict) else ([(f"COIN_{i}", v) for i, v in enumerate(items)] if isinstance(items, list) else [])
        for k, v in iterable:
            if not isinstance(v, dict):
                continue
            norm = _normalizar_ficha(str(k), v, fecha_default)
            if forzar_grad:
                norm["graduada"] = True
            if norm["moneda"] and es_moneda_historica_valida(norm["moneda"]):
                if norm.get("graduada"):
                    graduadas_out[norm["moneda"]] = norm
                    activas_out.pop(norm["moneda"], None)
                else:
                    activas_out[norm["moneda"]] = norm

    if "activas" in raw or "graduadas" in raw:
        _procesar(raw.get("activas"), False)
        _procesar(raw.get("graduadas"), True)
    else:
        _procesar(raw, False)

    return {
        "ultima_actualizacion": str(raw.get("ultima_actualizacion") or fecha_default),
        "activas": activas_out,
        "graduadas": graduadas_out,
    }


def _rutas_excel_disponibles() -> list:
    return [r for r in (ARCHIVO_EXCEL_UNICO,) + ARCHIVOS_EXCEL_HEREDADOS if os.path.exists(r)]


def importar_graduadas_desde_excel_unico(fecha_default: str) -> dict:
    grad_map = {}
    for ruta in _rutas_excel_disponibles():
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
            if "7_SEGUIMIENTO_GRADUADAS_30D" not in wb.sheetnames:
                wb.close()
                continue
            ws = wb["7_SEGUIMIENTO_GRADUADAS_30D"]
            for row in ws.iter_rows(min_row=5, values_only=True):
                if not row or len(row) < 14:
                    continue
                mon = str(row[1] or "").strip().upper()
                if not mon or not es_moneda_historica_valida(mon):
                    continue
                p_det = _a_float(row[3], default=0.0)
                p_grad = _a_float(row[5], default=p_det)
                prob_raw = _a_float(row[6], default=0.91)
                prob = max(round(prob_raw * 100.0 if 0 < prob_raw <= 1.0 else prob_raw, 1), UMBRAL_PROB_GRADUACION)
                p_max = max(_a_float(row[9], default=p_grad), p_grad, p_det)
                f_det = _normalizar_fecha_celda(row[2], fecha_default)
                f_grad = _normalizar_fecha_celda(row[4], f_det)
                candidato = {
                    "moneda": mon,
                    "fecha_inicio": f_det,
                    "fecha_graduacion": f_grad,
                    "precio_inicio": p_det,
                    "precio_graduacion": p_grad,
                    "precio_actual": p_grad if p_grad > 0 else p_max,
                    "precio_max": p_max,
                    "prob_ia": prob,
                    "catalogacion": "ROJA",
                    "etapa_blindaje": "3⭐⭐⭐ ROJO CERTIFICADO",
                    "escalada": str(row[7] or "PARCIAL (🔴)"),
                    "paso_pre_exp": str(row[8] or "SÍ (Verde Etapa 2)"),
                    "max_subida_det": _a_float(row[10], default=0.0),
                    "tiempo_pico_h": _a_float(row[11], default=0.0),
                    "tiempo_pico_d": _a_float(row[12], default=0.0),
                    "estado_30d": str(row[13] or "⏳ EN SEGUIMIENTO 30D"),
                    "ventana": "0-2 días",
                    "graduada": True,
                    "accion_matriz": "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO",
                    "dictamen": f"🛡️ Graduada a Pre-Explosión Verde (3⭐⭐⭐ ROJO CERTIFICADO • Prob {prob:.1f}% >= 90%)",
                }
                if mon not in grad_map or candidato["prob_ia"] > grad_map[mon]["prob_ia"]:
                    grad_map[mon] = candidato
            wb.close()
        except Exception:
            continue
    return grad_map


def importar_activas_desde_excel_unico(fecha_default: str) -> dict:
    act_map = {}
    for ruta in _rutas_excel_disponibles():
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
            if "2_RADAR_ACTIVO_IA" not in wb.sheetnames:
                wb.close()
                continue
            ws = wb["2_RADAR_ACTIVO_IA"]
            for row in ws.iter_rows(min_row=5, values_only=True):
                if not row or len(row) < 11:
                    continue
                mon = str(row[0] or "").strip().upper()
                if not mon or not es_moneda_historica_valida(mon):
                    continue
                etapa_raw = str(row[1] or "AMARILLO").strip().upper()
                cat = "ROJA" if "ROJ" in etapa_raw else ("AMARILLA" if "AMARILL" in etapa_raw else "VERDE")
                prob_raw = _a_float(row[2], default=0.5)
                prob = round(prob_raw * 100.0 if 0 < prob_raw <= 1.0 else prob_raw, 1)
                p_ini = _a_float(row[3], default=0.0)
                p_act = _a_float(row[4], default=p_ini)
                dictamen = str(row[10] or "")
                m_dia = re.search(r"Día\s+(\d+)/30", dictamen)
                ficha = _normalizar_ficha(mon, {
                    "moneda": mon,
                    "catalogacion": cat,
                    "prob_ia": prob,
                    "precio_inicio": p_ini,
                    "precio_actual": p_act,
                    "precio_max": max(p_ini, p_act),
                    "dias_radar": int(m_dia.group(1)) if m_dia else 0,
                    "estructura_1d": str(row[6] or "1d"),
                    "ventana": str(row[7] or "2-4 días"),
                    "accion_matriz": str(row[9] or ""),
                    "dictamen": dictamen,
                    "graduada": prob >= UMBRAL_PROB_GRADUACION,
                }, fecha_default)
                if not ficha["graduada"] and mon not in act_map:
                    act_map[mon] = ficha
            wb.close()
        except Exception:
            continue
    return act_map


# ==============================================================================
# MOTOR DE DATOS BINANCE (3 BANDAS + MULTI-TF + ORDER BOOK)
# ==============================================================================
def obtener_contexto_btc(tickers_24hr=None) -> str:
    if isinstance(tickers_24hr, list):
        for t in tickers_24hr:
            if t.get("symbol") == "BTCUSDT":
                chg = _a_float(t.get("priceChangePercent"), 0.0)
                return "ALCISTA" if chg >= 1.5 else ("BAJISTA" if chg <= -1.5 else "LATERAL")
    data = binance_get("/api/v3/ticker/24hr", {"symbol": "BTCUSDT"}, timeout=4)
    if not data:
        return "LATERAL"
    try:
        chg = float(data.get("priceChangePercent", 0))
        return "ALCISTA" if chg >= 1.5 else ("BAJISTA" if chg <= -1.5 else "LATERAL")
    except Exception:
        return "LATERAL"


def obtener_mapa_precios_spot(tickers_24hr=None) -> dict:
    mapa = {}
    fuente = tickers_24hr if isinstance(tickers_24hr, list) else binance_get("/api/v3/ticker/price", timeout=5)
    if isinstance(fuente, list):
        for t in fuente:
            sym = str(t.get("symbol") or "")
            if sym.endswith("USDT"):
                base = sym[:-4]
                p = _a_float(t.get("lastPrice") or t.get("price"), default=0.0)
                if p > 0 and es_moneda_historica_valida(base):
                    mapa[base] = p
    return mapa


def escanear_universo_3_bandas(tickers_24hr=None):
    tickers = tickers_24hr if isinstance(tickers_24hr, list) else binance_get("/api/v3/ticker/24hr", timeout=6)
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
        if not es_moneda_valida_en_vivo(base, precio):
            continue
        item = {"moneda": base, "symbol": sym, "precio": precio, "vol_24h": vol_usdt, "chg_24h": chg_24h}
        if 15_000_000 <= vol_usdt <= 60_000_000 and -8.0 <= chg_24h <= 18.0:
            banda_a.append(item)
        elif 1_500_000 <= vol_usdt < 15_000_000 and -10.0 <= chg_24h <= 15.0:
            banda_b.append(item)
        elif 600_000 <= vol_usdt < 1_500_000 and -5.0 <= chg_24h <= 15.0:
            banda_c.append(item)

    banda_a.sort(key=lambda x: x["vol_24h"], reverse=True)
    banda_b.sort(key=lambda x: (abs(x["chg_24h"]), -x["vol_24h"]))
    banda_c.sort(key=lambda x: x["chg_24h"], reverse=True)

    seleccion, vistos = [], set()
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
    ganancias = [max(cierres[i] - cierres[i - 1], 0.0) for i in range(1, len(cierres))]
    perdidas = [max(cierres[i - 1] - cierres[i], 0.0) for i in range(1, len(cierres))]
    avg_g = sum(ganancias[-periodo:]) / periodo
    avg_p = sum(perdidas[-periodo:]) / periodo
    return 100.0 if avg_p == 0 else round(100.0 - (100.0 / (1.0 + (avg_g / avg_p))), 1)


def analizar_multi_tf(symbol: str, precio_actual: float):
    k1d = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "1d", "limit": 30}, timeout=4)
    if not k1d:
        return None
    k4h = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "4h", "limit": 42}, timeout=4)
    k1h = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "1h", "limit": 48}, timeout=4)
    k15m = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "15m", "limit": 32}, timeout=4)
    depth = binance_get("/api/v3/depth", {"symbol": symbol, "limit": 15}, timeout=4)
    if not (k4h and k1h and k15m):
        return None

    max_30d = max(float(x[2]) for x in k1d)
    min_30d = min(float(x[3]) for x in k1d)
    fib_30d = round((precio_actual - min_30d) / max(max_30d - min_30d, 1e-12), 2)
    if fib_30d <= 0.28:
        estructura_1d = "Compresión Base 1d"
    elif fib_30d <= 0.48:
        estructura_1d = "Suelo / Base 1d"
    elif fib_30d <= 0.72:
        estructura_1d = "Recuperación 1d"
    else:
        estructura_1d = "Tramo Alto 1d"

    rangos_4h = [(float(x[2]) - float(x[3])) / max(float(x[4]), 1e-12) for x in k4h]
    compresion_4h = round((sum(rangos_4h[-6:]) / 6.0) / max(sum(rangos_4h[:-6]) / max(len(rangos_4h[:-6]), 1), 1e-9), 2)
    lows_4h = [float(x[3]) for x in k4h[-6:]]
    minimos_crecientes_4h = lows_4h[-1] >= lows_4h[0] and min(lows_4h[-3:]) >= min(lows_4h[:3])

    cierres_1h = [float(x[4]) for x in k1h]
    vols_1h = [float(x[7]) for x in k1h]
    vol_ratio_1h = round((sum(vols_1h[-3:]) / 3.0) / max(sum(vols_1h[:-3]) / max(len(vols_1h[:-3]), 1), 1e-9), 2)
    taker_buy_pct = round((sum(float(x[10]) for x in k1h[-6:]) / max(sum(vols_1h[-6:]), 1e-9)) * 100.0, 1)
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


def analizar_universo_paralelo(universo: list, max_workers: int = 16) -> dict:
    resultados = {}
    if not universo:
        return resultados
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futuros = [executor.submit(lambda c: (c["moneda"], analizar_multi_tf(c["symbol"], _a_float(c["precio"]))), cand) for cand in universo]
        for fut in as_completed(futuros):
            try:
                mon, mtf = fut.result()
                if mtf:
                    resultados[mon] = mtf
            except Exception:
                continue
    return resultados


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
        catalogacion, etapa_blindaje = "ROJA", "3⭐⭐⭐ ROJO CERTIFICADO"
    elif prob_ia >= 58.0 or mtf["gatillo_15m"] == "ACUMULACION_ACTIVA":
        catalogacion, etapa_blindaje = "AMARILLA", "2⭐⭐ AMARILLO"
    else:
        catalogacion, etapa_blindaje = "VERDE", "1⭐ VERDE"

    if prob_ia >= 85.0 and mtf["gatillo_15m"] == "RUPTURA_TEMPRANA":
        ventana, ventana_corta = "⚡ Inminente (0-2d • ~1.0d)", "0-2 días"
    elif prob_ia >= 68.0:
        ventana, ventana_corta = "🔥 Corto Plazo (2-4d • ~2.5d)", "2-4 días"
    else:
        ventana, ventana_corta = "🌱 Maduración (6-8d • ~6.5d)", "6-8 días"

    return {
        "prob_ia": prob_ia,
        "catalogacion": catalogacion,
        "etapa_blindaje": etapa_blindaje,
        "ventana": ventana,
        "ventana_corta": ventana_corta,
        "graduada": (catalogacion == "ROJA" and prob_ia >= UMBRAL_PROB_GRADUACION),
        "motivo": " + ".join(razones[:3]) if razones else f"Estructura/Absorción 4H ({mtf['compresion_4h']}x)",
    }


# ==============================================================================
# CARGA UNIFICADA, AUDITORÍA VELAS 1D/1H E HIDRATACIÓN MTF
# ==============================================================================
def _construir_registro_base(
    fecha: str, moneda: str, catalogacion: str = "VERDE", etapa_blindaje: str = "1⭐ VERDE",
    precio_ini: float = 0.0, var_24h: float = 0.0, vol_1h=1.0, taker_buy=50.0,
    btc_ctx: str = "LATERAL", precio_max: float = 0.0, max_subida: float = 0.0,
    max_dd: float = 0.0, tiempo_pico_h: float = 0.0, orden_mov: str = "LATERAL",
    ret_24h=None, ret_48h=None, estructura_1d: str = "1d", fib=0.5, rsi_1h: float = 50.0,
    resultado: str = "EN_SEGUIMIENTO_30D", paso_pre_exp: str = "NO", operada: str = "NO",
    origen: str = f"Cazador {VERSION_BOT}", filtro_caida: str = "OK",
    filtro_falso_verde: str = "NO_FALSO_VERDE", recurrencia: int = 1, rec_ley1: str = "NO (<3)",
    escalada: str = "NO (SOLO VERDE)", clasif_verde: str = "POTENCIAL_SUBIDA (MEDIO)",
    entrega_pre_exp: str = "RETENER_EN_CAZADOR", confluencia: str = "NO",
    motivo_6_leyes: str = "", ventana_subida: str = "2-4 días", periodo: str = "",
    nombre_mes: str = "", hora: str = "00:00",
):
    f_limpia = _normalizar_fecha_celda(fecha, "2026-12-01")
    per = str(periodo or f_limpia[:7] or "2026-12")[:7]
    mes_codigo = per.split("-")[1] if "-" in per and len(per.split("-")) > 1 else "12"
    nom_mes = str(nombre_mes or f"{per} • {MESES_ES.get(mes_codigo, 'Diciembre')}")
    p_ini_f = _a_float(precio_ini, 0.0)
    return {
        "fecha": f_limpia, "periodo": per, "nombre_mes": nom_mes, "hora": str(hora or "00:00")[:5],
        "moneda": str(moneda or "").strip().upper(),
        "catalogacion": str(catalogacion or "VERDE").upper().strip(),
        "etapa_blindaje": str(etapa_blindaje or "1⭐ VERDE"),
        "precio_ini": p_ini_f, "var_24h": _a_float(var_24h, 0.0),
        "vol_1h": vol_1h, "taker_buy": taker_buy, "btc_ctx": str(btc_ctx or "LATERAL"),
        "precio_max": max(_a_float(precio_max, p_ini_f), p_ini_f),
        "max_subida": _a_float(max_subida, 0.0), "max_dd": _a_float(max_dd, 0.0),
        "tiempo_pico_h": _a_float(tiempo_pico_h, 0.0), "orden_mov": str(orden_mov or "LATERAL"),
        "ret_24h": ret_24h, "ret_48h": ret_48h, "estructura_1d": str(estructura_1d or "1d"),
        "fib": fib, "rsi_1h": _a_float(rsi_1h, 50.0),
        "resultado": str(resultado or "EN_SEGUIMIENTO_30D"),
        "paso_pre_exp": str(paso_pre_exp or "NO"), "operada": str(operada or "NO"),
        "origen": str(origen or f"Cazador {VERSION_BOT}"),
        "filtro_caida": str(filtro_caida or "OK"),
        "filtro_falso_verde": str(filtro_falso_verde or "NO_FALSO_VERDE"),
        "recurrencia": max(int(_a_float(recurrencia, 1)), 1),
        "rec_ley1": str(rec_ley1 or "NO (<3)"), "escalada": str(escalada or "NO (SOLO VERDE)"),
        "clasif_verde": str(clasif_verde or "POTENCIAL_SUBIDA (MEDIO)"),
        "entrega_pre_exp": str(entrega_pre_exp or "RETENER_EN_CAZADOR"),
        "confluencia": str(confluencia or "NO"), "motivo_6_leyes": str(motivo_6_leyes or ""),
        "ventana_subida": str(ventana_subida or "2-4 días"),
    }


def cargar_registros_maestros(historial_perlas: dict = None, ganadoras_raw=None, fecha_default: str = ""):
    registros = []
    for ruta in _rutas_excel_disponibles():
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
            if "3_REGISTRO_MAESTRO" not in wb.sheetnames:
                wb.close()
                continue
            ws = wb["3_REGISTRO_MAESTRO"]
            for row in ws.iter_rows(min_row=5, values_only=True):
                if not row or len(row) < 37:
                    continue
                moneda = str(row[5] or "").strip().upper()
                fecha = _normalizar_fecha_celda(row[1], "")
                if not moneda or not fecha or not es_moneda_historica_valida(moneda):
                    continue
                precio_ini = _a_float(row[8], default=0.0)
                registros.append(_construir_registro_base(
                    fecha=fecha, periodo=str(row[2] or fecha[:7]),
                    nombre_mes=str(row[3] or ""), hora=str(row[4] or "00:00"),
                    moneda=moneda, catalogacion=str(row[6] or "VERDE").upper().strip(),
                    etapa_blindaje=str(row[7] or "1⭐ VERDE"), precio_ini=precio_ini,
                    var_24h=_a_float(row[9], default=0.0), vol_1h=row[10],
                    taker_buy=row[11], btc_ctx=str(row[12] or "LATERAL"),
                    precio_max=_a_float(row[13], default=precio_ini),
                    max_subida=_a_float(row[14], default=0.0),
                    max_dd=_a_float(row[15], default=0.0),
                    tiempo_pico_h=_a_float(row[16], default=0.0),
                    orden_mov=str(row[17] or "LATERAL"),
                    ret_24h=row[18], ret_48h=row[19],
                    estructura_1d=str(row[20] or "1d"), fib=row[21],
                    rsi_1h=_a_float(row[22], default=50.0),
                    resultado=str(row[23] or "EN_SEGUIMIENTO_30D"),
                    paso_pre_exp=str(row[24] or "NO"),
                    operada=str(row[25] or "NO"),
                    origen=str(row[26] or "HISTORICO_UNIFICADO"),
                    filtro_caida=str(row[27] or "OK"),
                    filtro_falso_verde=str(row[28] or "NO_FALSO_VERDE"),
                    recurrencia=int(_a_float(row[29], default=1)),
                    rec_ley1=str(row[30] or "NO (<3)"),
                    escalada=str(row[31] or "NO (SOLO VERDE)"),
                    clasif_verde=str(row[32] or "POTENCIAL_SUBIDA (MEDIO)"),
                    entrega_pre_exp=str(row[33] or "RETENER_EN_CAZADOR"),
                    confluencia=str(row[34] or "NO"),
                    motivo_6_leyes=str(row[35] or ""),
                    ventana_subida=str(row[36] or "2-4 días"),
                ))
            wb.close()
        except Exception:
            continue

    if isinstance(historial_perlas, dict):
        fichas_all = []
        for k in ("graduadas", "activas"):
            grp = historial_perlas.get(k)
            fichas_all.extend(grp.values() if isinstance(grp, dict) else (grp if isinstance(grp, list) else []))
        for f in fichas_all:
            if not isinstance(f, dict):
                continue
            mon = str(f.get("moneda") or "").strip().upper()
            fecha = _normalizar_fecha_celda(f.get("fecha_inicio"), fecha_default)
            if not mon or not fecha or not es_moneda_historica_valida(mon):
                continue
            p_ini = _a_float(f.get("precio_inicio"), 0.0)
            p_max = max(_a_float(f.get("precio_max"), p_ini), p_ini)
            max_sub = ((p_max - p_ini) / p_ini) if p_ini > 0 else _a_float(f.get("avance_seq"), 0.0)
            grad = bool(f.get("graduada"))
            registros.append(_construir_registro_base(
                fecha=fecha, moneda=mon, catalogacion=_normalizar_catalogacion(f),
                etapa_blindaje=str(f.get("etapa_blindaje") or "1⭐ VERDE"),
                precio_ini=p_ini, vol_1h=_a_float(f.get("vol_ratio_1h"), 1.0),
                precio_max=p_max, max_subida=max_sub,
                estructura_1d=str(f.get("estructura_1d") or "1d"),
                fib=_a_float(f.get("fib_30d"), 0.5), rsi_1h=_a_float(f.get("rsi_1h"), 50.0),
                paso_pre_exp="SÍ (Pre-Exp)" if grad else "NO", origen="historial_perlas.json",
                entrega_pre_exp="APROBADA_A_PRE_EXPLOSION" if grad else "RETENER_EN_CAZADOR",
                confluencia="SÍ (65.5%)" if grad else "NO",
                motivo_6_leyes=str(f.get("motivo") or ""), ventana_subida=str(f.get("ventana") or "2-4 días"),
            ))

    lista_gan = ganadoras_raw if isinstance(ganadoras_raw, list) else (ganadoras_raw.get("ganadoras", []) if isinstance(ganadoras_raw, dict) else [])
    for g in lista_gan:
        if not isinstance(g, dict):
            continue
        mon = str(g.get("moneda") or "").strip().upper()
        fecha = _normalizar_fecha_celda(g.get("fecha"), fecha_default)
        if not mon or not fecha or not es_moneda_historica_valida(mon):
            continue
        max_sub = _a_float(g.get("max_subida"), 0.08)
        if max_sub > 1.0:
            max_sub /= 100.0
        p_ini = _a_float(g.get("precio_inicio") or g.get("precio_ini"), 0.0)
        p_max = _a_float(g.get("precio_max"), p_ini * (1.0 + max_sub) if p_ini > 0 else 0.0)
        registros.append(_construir_registro_base(
            fecha=fecha, moneda=mon, catalogacion="ROJA", etapa_blindaje="3⭐⭐⭐ ROJO CERTIFICADO",
            precio_ini=p_ini, precio_max=p_max, max_subida=max(max_sub, UMBRAL_REBOTE_PCT),
            resultado=str(g.get("resultado") or "REBOTE_EXITOSO (>=+8%)"),
            paso_pre_exp="SÍ (Ganadoras)", origen="historial_ganadoras.json",
            entrega_pre_exp="APROBADA_A_PRE_EXPLOSION", confluencia="SÍ (65.5%)",
        ))
    return registros


def deduplicar_registros(registros):
    unicos = {}
    for reg in registros:
        clave = (reg["fecha"], reg["moneda"], reg["catalogacion"])
        if clave not in unicos:
            unicos[clave] = reg
        else:
            actual = unicos[clave]
            if _a_float(reg.get("max_subida")) > _a_float(actual.get("max_subida")):
                actual["max_subida"] = reg.get("max_subida")
            if _a_float(reg.get("precio_max")) > _a_float(actual.get("precio_max")):
                actual["precio_max"] = reg.get("precio_max")
            if _a_float(actual.get("precio_ini")) <= 0 and _a_float(reg.get("precio_ini")) > 0:
                actual["precio_ini"] = reg.get("precio_ini")
            if _a_float(reg.get("max_dd")) < _a_float(actual.get("max_dd")):
                actual["max_dd"] = reg.get("max_dd")
            if _a_float(actual.get("tiempo_pico_h")) <= 0 and _a_float(reg.get("tiempo_pico_h")) > 0:
                actual["tiempo_pico_h"] = reg.get("tiempo_pico_h")
            if actual.get("ret_24h") is None and reg.get("ret_24h") is not None:
                actual["ret_24h"] = reg.get("ret_24h")
            if actual.get("ret_48h") is None and reg.get("ret_48h") is not None:
                actual["ret_48h"] = reg.get("ret_48h")
            if actual.get("orden_mov") in (None, "", "LATERAL", "DEBILIDAD_15M") and reg.get("orden_mov") not in (None, "", "LATERAL"):
                actual["orden_mov"] = reg.get("orden_mov")
            if not actual.get("motivo_6_leyes") and reg.get("motivo_6_leyes"):
                actual["motivo_6_leyes"] = reg.get("motivo_6_leyes")
            if reg.get("paso_pre_exp", "").startswith("SÍ"):
                actual["paso_pre_exp"] = reg["paso_pre_exp"]
    lista = list(unicos.values())
    lista.sort(key=lambda x: (x["fecha"], x["hora"], x["moneda"]))
    return lista


def enriquecer_6_leyes_y_auditar(registros, precios_vivos: dict, hoy_dt: datetime, velas_1d_map: dict = None):
    velas_1d_map = velas_1d_map or {}
    por_moneda = defaultdict(list)
    for r in registros:
        por_moneda[r["moneda"]].append(r)

    for moneda, items in por_moneda.items():
        rep = max(len({x["fecha"] for x in items if x.get("fecha")}), 1)
        colores = {x["catalogacion"] for x in items}
        tiene_v, tiene_a, tiene_r = "VERDE" in colores, "AMARILLA" in colores, "ROJA" in colores

        if tiene_v and tiene_a and tiene_r:
            escalada_txt = "SI (🟢->🟡->🔴)"
        elif tiene_r and (tiene_v or tiene_a):
            escalada_txt = "PARCIAL (🟢→🔴)" if tiene_v else "PARCIAL (🟡→🔴)"
        elif tiene_v and tiene_a:
            escalada_txt = "PARCIAL (🟢->🟡)"
        elif tiene_r:
            escalada_txt = "PARCIAL (🔴)"
        else:
            escalada_txt = "NO (SOLO VERDE)"

        velas_mon = velas_1d_map.get(moneda, [])
        for x in items:
            x["recurrencia"] = rep
            x["rec_ley1"] = "SI (>=3)" if rep >= 3 else "NO (<3)"
            x["escalada"] = escalada_txt
            try:
                f_dt = datetime.strptime(f"{x['fecha']} {str(x.get('hora') or '00:00')[:5]}", "%Y-%m-%d %H:%M").replace(tzinfo=TZ_ART)
                delta_h = max((hoy_dt - f_dt).total_seconds() / 3600.0, 0.0)
                dias_trans = max((hoy_dt.date() - f_dt.date()).days, 0)
            except Exception:
                delta_h, dias_trans = 720.0, 30

            p_vivo = _a_float(precios_vivos.get(moneda), default=0.0)
            p_ini = _a_float(x.get("precio_ini"), default=0.0)

            if velas_mon and dias_trans <= DIAS_SEGUIMIENTO_OBLIGATORIO and p_ini > 0:
                velas_post = [v for v in velas_mon if v["fecha"] >= str(x.get("fecha") or "")[:10]]
                if velas_post:
                    dia_stop_idx, dia_subio_idx = None, None
                    for idx_v, v in enumerate(velas_post):
                        v_high, v_low = _a_float(v.get("high"), p_ini), _a_float(v.get("low"), p_ini)
                        if v_high > _a_float(x.get("precio_max"), default=p_ini):
                            x["precio_max"] = v_high
                            x["max_subida"] = round((v_high - p_ini) / p_ini, 6)
                            x["tiempo_pico_h"] = round(max(delta_h, 2.0), 1) if idx_v == 0 else round(idx_v * 24.0, 1)
                        dd_v = round((v_low - p_ini) / p_ini, 6)
                        if dd_v < _a_float(x.get("max_dd"), default=0.0):
                            x["max_dd"] = dd_v
                        if dia_stop_idx is None and dd_v <= STOP_OPTIMO_CALIBRADO:
                            dia_stop_idx = idx_v
                        if dia_subio_idx is None and ((v_high - p_ini) / p_ini) >= 0.04:
                            dia_subio_idx = idx_v
                    if dia_subio_idx is not None and (dia_stop_idx is None or dia_subio_idx < dia_stop_idx):
                        x["orden_mov"] = "SUBIÓ PRIMERO"
                    elif dia_stop_idx is not None and (dia_subio_idx is None or dia_stop_idx < dia_subio_idx):
                        x["orden_mov"] = "CAYÓ PRIMERO"
                    if len(velas_post) >= 2 and x.get("ret_24h") is None and _a_float(velas_post[1].get("close")) > 0:
                        x["ret_24h"] = round((_a_float(velas_post[1]["close"]) - p_ini) / p_ini, 6)
                    if len(velas_post) >= 3 and x.get("ret_48h") is None and _a_float(velas_post[2].get("close")) > 0:
                        x["ret_48h"] = round((_a_float(velas_post[2]["close"]) - p_ini) / p_ini, 6)

            if p_vivo > 0 and dias_trans <= DIAS_SEGUIMIENTO_OBLIGATORIO and p_ini > 0:
                if p_vivo > _a_float(x.get("precio_max"), default=p_ini):
                    x["precio_max"] = p_vivo
                    x["max_subida"] = round((p_vivo - p_ini) / p_ini, 6)
                    if delta_h > 0:
                        x["tiempo_pico_h"] = round(delta_h, 1)
                dd_actual = round((p_vivo - p_ini) / p_ini, 6)
                if dd_actual < _a_float(x.get("max_dd"), default=0.0):
                    x["max_dd"] = dd_actual

            max_sub = _a_float(x.get("max_subida"), default=0.0)
            max_dd = _a_float(x.get("max_dd"), default=0.0)
            falso_verde = str(x.get("filtro_falso_verde") or "NO_FALSO_VERDE")

            orden_actual = str(x.get("orden_mov") or "LATERAL").upper()
            if max_sub >= 0.04 and max_dd > STOP_OPTIMO_CALIBRADO:
                x["orden_mov"] = "SUBIÓ PRIMERO"
            elif max_dd <= STOP_OPTIMO_CALIBRADO and max_sub < 0.04:
                x["orden_mov"] = "CAYÓ PRIMERO"
            elif orden_actual not in ("SUBIÓ PRIMERO", "CAYÓ PRIMERO"):
                x["orden_mov"] = "LATERAL"

            if max_sub >= OBJETIVO_GANADORA_PCT:
                x["resultado"], x["paso_pre_exp"] = "GANADORA_OBJETIVO (>=+10%)", "SÍ (Ganadoras)"
            elif max_sub >= UMBRAL_REBOTE_PCT:
                x["resultado"], x["paso_pre_exp"] = "REBOTE_EXITOSO (>=+8%)", "SÍ (Ganadoras)"
            elif dias_trans <= DIAS_SEGUIMIENTO_OBLIGATORIO and (str(x.get("resultado", "")).startswith("EN_") or x.get("resultado") == "LATERAL_SIN_IMPULSO"):
                x["resultado"] = f"EN_SEGUIMIENTO_30D (Día {dias_trans}/30)"
            elif max_sub >= 0.04:
                x["resultado"] = "AVANCE_MODERADO (+4% a +8%)"
            elif max_dd <= -0.07:
                x["resultado"] = "INVALIDADA (<-7%)"
            elif dias_trans > DIAS_SEGUIMIENTO_OBLIGATORIO and str(x.get("resultado", "")).startswith("EN_SEGUIMIENTO"):
                x["resultado"] = "LATERAL_SIN_IMPULSO"

            if max_dd <= -0.08 or falso_verde.startswith("FALSO_VERDE"):
                x["filtro_caida"] = "CAIDA_LIBRE" if max_dd <= -0.08 else "OK"
                if not falso_verde.startswith("FALSO_VERDE"):
                    x["filtro_falso_verde"] = "FALSO_VERDE_CAIDA"
                x["clasif_verde"] = "FALSO_VERDE / DESCARTAR"
                x["entrega_pre_exp"] = "DESCARTADA_MALEZA"
                x["motivo_6_leyes"] = f"Bloqueada: {x['filtro_falso_verde']}"
            elif rep >= 3 and tiene_r:
                x["clasif_verde"] = "POTENCIAL_SUBIDA (ALTA >=90%)"
                x["entrega_pre_exp"] = "APROBADA_A_PRE_EXPLOSION"
                x["confluencia"] = "SÍ (65.5%)"
                x["motivo_6_leyes"] = "Cumple 6 Leyes + Limpieza Rojo (>=90%) -> Pasa a Pre-Explosión Verde"
            else:
                x["clasif_verde"] = "POTENCIAL_SUBIDA (MEDIO)"
                x["entrega_pre_exp"] = "RETENER_EN_CAZADOR"
                if not x.get("motivo_6_leyes"):
                    x["motivo_6_leyes"] = "En seguimiento 30d; aguarda confirmación Rojo >=90%"
    return registros


def calcular_probabilidad_real_ficha(f: dict, stats_mon: dict = None) -> float:
    prob_base = _a_float(f.get("prob_ia"), 0.0)
    es_grad = bool(f.get("graduada")) or prob_base >= UMBRAL_PROB_GRADUACION
    if not es_grad:
        return round(min(max(prob_base if prob_base > 0 else 52.0, 40.0), 89.9), 1)

    rep = int(_a_float((stats_mon or {}).get("rep") or f.get("recurrencia"), 1))
    wins = int(_a_float((stats_mon or {}).get("wins") or f.get("wins"), 0))
    est_1d = str(f.get("estructura_1d") or "1d")
    fib = _a_float(f.get("fib_30d"), 0.5)
    comp_4h = _a_float(f.get("compresion_4h"), 1.0)
    rsi_1h = _a_float(f.get("rsi_1h"), 50.0)
    vol_1h = _a_float(f.get("vol_ratio_1h"), 1.0)
    ob = _a_float(f.get("ob_ratio"), 1.0)
    escalada = str(f.get("escalada") or "")

    score = 90.0
    score += 1.4 if "SI (🟢->🟡->🔴)" in escalada else (0.7 if "PARCIAL" in escalada else 0.0)
    score += 1.5 if rep >= 20 else (1.0 if rep >= 10 else (0.5 if rep >= 5 else 0.0))
    score += 1.1 if wins >= 5 else (0.6 if wins >= 2 else 0.0)
    score += 0.8 if est_1d in ("Compresión Base 1d", "Suelo / Base 1d") else (0.5 if est_1d == "Tramo Alto 1d" else 0.0)
    if 0.15 <= fib <= 0.48:
        score += 0.4
    if comp_4h < 0.95:
        score += 0.4
    if 42.0 <= rsi_1h <= 65.0:
        score += 0.4
    if vol_1h >= 1.15:
        score += 0.5
    if ob >= 1.25:
        score += 0.5
    if prob_base >= 90.0 and abs(prob_base - 91.0) > 0.05:
        score = max(score, prob_base)
    return round(min(max(score, 90.0), 96.5), 1)


def auditar_retornos_24h_48h_binance(registros: list, hoy_dt: datetime, max_monedas: int = 30):
    pendientes_por_mon = defaultdict(list)
    for r in registros:
        if _a_float(r.get("precio_ini"), 0.0) <= 0:
            continue
        if r.get("ret_24h") is not None and r.get("ret_48h") is not None:
            continue
        try:
            dt_sig = datetime.strptime(f"{str(r.get('fecha'))[:10]} {str(r.get('hora') or '00:00')[:5]}", "%Y-%m-%d %H:%M").replace(tzinfo=TZ_ART)
            horas_trans = (hoy_dt - dt_sig).total_seconds() / 3600.0
            if 24.0 <= horas_trans <= 168.0:
                pendientes_por_mon[r["moneda"]].append((r, dt_sig, horas_trans))
        except Exception:
            continue

    if not pendientes_por_mon:
        return

    monedas_ord = sorted(pendientes_por_mon.keys(), key=lambda m: max(x[1] for x in pendientes_por_mon[m]), reverse=True)[:max_monedas]

    def _fetch_1h(mon):
        kl = binance_get("/api/v3/klines", {"symbol": f"{mon}USDT", "interval": "1h", "limit": 168}, timeout=4)
        return mon, kl if isinstance(kl, list) else []

    with ThreadPoolExecutor(max_workers=12) as ex:
        for mon, klines in ex.map(_fetch_1h, monedas_ord):
            if not klines:
                continue
            for reg, dt_sig, horas_trans in pendientes_por_mon[mon]:
                p_ini = _a_float(reg.get("precio_ini"), 0.0)
                if p_ini <= 0:
                    continue
                ts_ini_ms = int(dt_sig.astimezone(timezone.utc).timestamp() * 1000)
                ts_24_ms, ts_48_ms = ts_ini_ms + 86400000, ts_ini_ms + 172800000
                c_24, c_48 = None, None
                max_p, min_p = _a_float(reg.get("precio_max"), p_ini), p_ini
                for k in klines:
                    k_open_ms = int(k[0])
                    if k_open_ms < ts_ini_ms:
                        continue
                    h_k, l_k, c_k = _a_float(k[2], 0.0), _a_float(k[3], 0.0), _a_float(k[4], 0.0)
                    if h_k > max_p:
                        max_p = h_k
                    if 0 < l_k < min_p:
                        min_p = l_k
                    if k_open_ms <= ts_24_ms and c_k > 0:
                        c_24 = c_k
                    if k_open_ms <= ts_48_ms and c_k > 0:
                        c_48 = c_k
                if reg.get("ret_24h") is None and horas_trans >= 24.0 and c_24 and c_24 > 0:
                    reg["ret_24h"] = round((c_24 - p_ini) / p_ini, 4)
                if reg.get("ret_48h") is None and horas_trans >= 48.0 and c_48 and c_48 > 0:
                    reg["ret_48h"] = round((c_48 - p_ini) / p_ini, 4)
                if max_p > _a_float(reg.get("precio_max"), p_ini):
                    reg["precio_max"] = max_p
                    reg["max_subida"] = round((max_p - p_ini) / p_ini, 6)
                if min_p < p_ini:
                    dd_calc = round((min_p - p_ini) / p_ini, 6)
                    if dd_calc < _a_float(reg.get("max_dd"), 0.0):
                        reg["max_dd"] = dd_calc


def hidratar_fichas_desde_registros_maestros(activas: dict, graduadas: dict, todos_registros: list, precios_vivos: dict, hoy_dt: datetime, velas_1d_map: dict = None):
    velas_1d_map = velas_1d_map or {}
    por_moneda = defaultdict(list)
    for reg in todos_registros:
        if reg.get("moneda"):
            por_moneda[reg["moneda"]].append(reg)
    for mon in por_moneda:
        por_moneda[mon].sort(key=lambda x: (str(x.get("fecha") or ""), str(x.get("hora") or "00:00")))

    def _parse_dt(f_str: str, h_str: str = "00:00") -> datetime:
        try:
            return datetime.strptime(f"{str(f_str)[:10]} {str(h_str or '00:00')[:5]}", "%Y-%m-%d %H:%M").replace(tzinfo=TZ_ART)
        except Exception:
            return hoy_dt

    for es_grad_grupo, coleccion in ((True, graduadas), (False, activas)):
        for mon, f in coleccion.items():
            items = por_moneda.get(mon, [])
            validos = [x for x in items if _a_float(x.get("precio_ini"), 0.0) > 0]
            if validos:
                primero = validos[0]
                p_det_hist = _a_float(primero.get("precio_ini"), 0.0)
                f_det_hist = str(primero.get("fecha") or f.get("fecha_inicio") or "")[:10]
                if _a_float(f.get("precio_inicio"), 0.0) <= 0 or (f_det_hist and str(f.get("fecha_inicio") or "")[:10] > f_det_hist):
                    f["precio_inicio"] = p_det_hist
                    if f_det_hist:
                        f["fecha_inicio"] = f_det_hist

                grad_rows = [
                    x for x in items
                    if str(x.get("origen") or "") == "historial_ganadoras.json"
                    or "ROJO CERTIFICADO" in str(x.get("etapa_blindaje") or "")
                    or str(x.get("paso_pre_exp") or "").startswith("SÍ")
                    or str(x.get("catalogacion") or "") == "ROJA"
                ]
                grad_validos = [x for x in grad_rows if _a_float(x.get("precio_ini"), 0.0) > 0]
                if grad_validos and _a_float(f.get("precio_graduacion"), 0.0) <= 0:
                    f["precio_graduacion"] = _a_float(grad_validos[0].get("precio_ini"), 0.0)
                    f["fecha_graduacion"] = str(grad_validos[0].get("fecha") or f.get("fecha_graduacion") or f["fecha_inicio"])[:10]
                elif grad_rows and _a_float(f.get("precio_graduacion"), 0.0) <= 0:
                    fecha_g_obj = str(grad_rows[0].get("fecha") or f.get("fecha_graduacion") or f["fecha_inicio"])[:10]
                    f["fecha_graduacion"] = fecha_g_obj
                    mismo_dia = [x for x in validos if str(x.get("fecha") or "")[:10] == fecha_g_obj]
                    if mismo_dia:
                        f["precio_graduacion"] = _a_float(mismo_dia[0].get("precio_ini"), 0.0)
                    else:
                        p_kline = obtener_precio_historico_binance_1d(mon, fecha_g_obj)
                        f["precio_graduacion"] = p_kline if p_kline > 0 else _a_float(min(validos, key=lambda x: abs((_parse_dt(x["fecha"], x.get("hora")) - _parse_dt(fecha_g_obj)).total_seconds())).get("precio_ini"), 0.0)

                p_vivo = _a_float(precios_vivos.get(mon), default=0.0)
                if p_vivo > 0:
                    f["precio_actual"] = p_vivo
                elif _a_float(f.get("precio_actual"), 0.0) <= 0:
                    f["precio_actual"] = _a_float(validos[-1].get("precio_ini"), 0.0)

                f_det_actual = str(f.get("fecha_inicio") or f_det_hist)[:10]
                desde_det = [x for x in items if str(x.get("fecha") or "")[:10] >= f_det_actual]
                max_maestro = max((_a_float(x.get("precio_max"), 0.0) for x in desde_det), default=0.0)
                max_velas = max((_a_float(v.get("high"), 0.0) for v in velas_1d_map.get(mon, []) if v["fecha"] >= f_det_actual), default=0.0)
                f["precio_max"] = max(_a_float(f.get("precio_max"), 0.0), _a_float(f.get("precio_inicio"), 0.0), _a_float(f.get("precio_graduacion"), 0.0), _a_float(f.get("precio_actual"), 0.0), max_maestro, max_velas)

                if items[-1].get("escalada"):
                    f["escalada"] = str(items[-1]["escalada"])

                dt_d = _parse_dt(f.get("fecha_inicio"), primero.get("hora", "00:00"))
                dt_g = _parse_dt(f.get("fecha_graduacion") or f.get("fecha_inicio"))
                if dt_g > dt_d:
                    t_horas = round((dt_g - dt_d).total_seconds() / 3600.0, 1)
                else:
                    tp_hist = [_a_float(x.get("tiempo_pico_h"), 0.0) for x in desde_det if _a_float(x.get("tiempo_pico_h"), 0.0) > 0]
                    t_horas = round(tp_hist[0], 1) if tp_hist else _a_float(f.get("tiempo_pico_h"), 0.0)
                f["tiempo_pico_h"] = t_horas
                f["tiempo_pico_d"] = round(t_horas / 24.0, 2)

                con_mtf = [x for x in reversed(items) if str(x.get("estructura_1d") or "1d") != "1d" or abs(_a_float(x.get("rsi_1h"), 50.0) - 50.0) > 0.1 or abs(_a_float(x.get("vol_1h"), 1.0) - 1.0) > 0.01]
                ref_mtf = con_mtf[0] if con_mtf else items[-1]
                if str(f.get("estructura_1d") or "1d") == "1d" and ref_mtf.get("estructura_1d"):
                    f["estructura_1d"] = str(ref_mtf["estructura_1d"])
                if abs(_a_float(f.get("fib_30d"), 0.5) - 0.5) < 1e-6 and ref_mtf.get("fib") is not None:
                    f["fib_30d"] = _a_float(ref_mtf.get("fib"), 0.5)
                if abs(_a_float(f.get("rsi_1h"), 50.0) - 50.0) < 1e-6 and ref_mtf.get("rsi_1h") is not None:
                    f["rsi_1h"] = _a_float(ref_mtf.get("rsi_1h"), 50.0)
                if abs(_a_float(f.get("vol_ratio_1h"), 1.0) - 1.0) < 1e-6 and ref_mtf.get("vol_1h") is not None:
                    f["vol_ratio_1h"] = _a_float(ref_mtf.get("vol_1h"), 1.0)
                f["recurrencia"] = max(int(_a_float(f.get("recurrencia"), 1)), len({x["fecha"] for x in items if x.get("fecha")}))
                f["wins"] = sum(1 for x in items if _a_float(x.get("max_subida"), 0.0) >= UMBRAL_REBOTE_PCT)

            p_ini = _a_float(f.get("precio_inicio"), 0.0)
            p_act = _a_float(f.get("precio_actual"), 0.0)
            if p_ini > 0 and _a_float(f.get("precio_graduacion"), 0.0) <= 0:
                f["precio_graduacion"] = p_ini
            if p_ini > 0 and p_act > 0:
                f["avance_seq"] = round((p_act - p_ini) / p_ini, 6)

            try:
                f_ref_dias = str((f.get("fecha_graduacion") if es_grad_grupo else f.get("fecha_inicio")) or f.get("fecha_inicio") or "")[:10]
                dt_ref = datetime.strptime(f_ref_dias, "%Y-%m-%d").replace(tzinfo=TZ_ART)
                f["dias_radar"] = max((hoy_dt.date() - dt_ref.date()).days, 0)
            except Exception:
                pass

            if es_grad_grupo or f.get("graduada"):
                prob_v = calcular_probabilidad_real_ficha(f)
                f["prob_ia"] = prob_v
                f["graduada"] = True
                dias_real = int(_a_float(f.get("dias_radar"), 0))
                dias_g = min(dias_real, DIAS_SEGUIMIENTO_OBLIGATORIO)
                f["ciclo_30d_completado"] = dias_real >= DIAS_SEGUIMIENTO_OBLIGATORIO
                f["accion_matriz"] = "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO"
                f["dictamen"] = f"🛡️ Graduada a Pre-Explosión Verde (3⭐⭐⭐ ROJO CERTIFICADO • Prob {prob_v:.1f}% >= 90% • Día {dias_g}/30)"


def actualizar_fichas_seguimiento_global(activas: dict, graduadas: dict, precios_vivos: dict, hoy_dt: datetime):
    for mon, f in list(graduadas.items()):
        if not es_moneda_historica_valida(mon):
            graduadas.pop(mon, None)
            continue
        p_ini = _a_float(f.get("precio_inicio"), 0.0)
        p_vivo = _a_float(precios_vivos.get(mon), default=_a_float(f.get("precio_actual"), p_ini))
        if p_vivo > 0:
            f["precio_actual"] = p_vivo
            if p_vivo > _a_float(f.get("precio_max"), p_ini):
                f["precio_max"] = p_vivo
                try:
                    f_dt = datetime.strptime(str(f.get("fecha_inicio"))[:10], "%Y-%m-%d").replace(tzinfo=TZ_ART)
                    horas = round(max((hoy_dt - f_dt).total_seconds() / 3600.0, 0.0), 1)
                    f["tiempo_pico_h"], f["tiempo_pico_d"] = horas, round(horas / 24.0, 2)
                except Exception:
                    pass
        if p_ini > 0 and _a_float(f.get("precio_actual")) > 0:
            f["avance_seq"] = round((_a_float(f["precio_actual"]) - p_ini) / p_ini, 6)
        try:
            f_dt = datetime.strptime(str(f.get("fecha_graduacion") or f.get("fecha_inicio"))[:10], "%Y-%m-%d").replace(tzinfo=TZ_ART)
            f["dias_radar"] = max((hoy_dt.date() - f_dt.date()).days, 0)
        except Exception:
            pass
        f["graduada"] = True
        activas.pop(mon, None)

    for mon, f in list(activas.items()):
        if not es_moneda_historica_valida(mon):
            activas.pop(mon, None)
            continue
        p_ini = _a_float(f.get("precio_inicio"), 0.0)
        p_vivo = _a_float(precios_vivos.get(mon), default=_a_float(f.get("precio_actual"), p_ini))
        if p_vivo > 0:
            f["precio_actual"] = p_vivo
            if p_vivo > _a_float(f.get("precio_max"), p_ini):
                f["precio_max"] = p_vivo
        if p_ini > 0 and _a_float(f.get("precio_actual")) > 0:
            f["avance_seq"] = round((_a_float(f["precio_actual"]) - p_ini) / p_ini, 6)
        try:
            f_dt = datetime.strptime(str(f.get("fecha_inicio"))[:10], "%Y-%m-%d").replace(tzinfo=TZ_ART)
            dias = max((hoy_dt.date() - f_dt.date()).days, 0)
            f["dias_radar"] = dias
            if dias > DIAS_SEGUIMIENTO_OBLIGATORIO:
                activas.pop(mon, None)
                continue
        except Exception:
            pass
        cat = _normalizar_catalogacion(f)
        prob_ia = _a_float(f.get("prob_ia"), 50.0)
        etapa_blindaje = f.get("etapa_blindaje") or "1⭐ VERDE"
        f["dictamen"] = f"⏳ {_etapa_radar_masculina(cat).title()} en Limpieza ({etapa_blindaje} • Prob {prob_ia:.1f}% < 90% • Día {f.get('dias_radar', 0)}/30)"


def consolidar_ganadoras_unificadas(ganadoras_raw, todos_registros: list) -> dict:
    base_items = list(ganadoras_raw) if isinstance(ganadoras_raw, list) else (list(ganadoras_raw.get("ganadoras", [])) if isinstance(ganadoras_raw, dict) else [])
    for r in todos_registros:
        max_sub = _a_float(r.get("max_subida"), 0.0)
        if max_sub >= UMBRAL_REBOTE_PCT:
            base_items.append({
                "moneda": r["moneda"], "fecha": r["fecha"],
                "precio_inicio": _a_float(r.get("precio_ini"), 0.0),
                "precio_max": _a_float(r.get("precio_max"), 0.0),
                "max_subida": round(max_sub, 6), "resultado": r["resultado"],
            })
    dedup = {}
    for g in base_items:
        if not isinstance(g, dict):
            continue
        mon = str(g.get("moneda") or "").strip().upper()
        if not mon or not es_moneda_historica_valida(mon):
            continue
        fecha = _normalizar_fecha_celda(g.get("fecha"), "")
        sub = _a_float(g.get("max_subida"), 0.0)
        if sub > 1.0:
            sub /= 100.0
        clave = (mon, fecha)
        if clave not in dedup or sub > _a_float(dedup[clave].get("max_subida"), 0.0):
            dedup[clave] = {
                "moneda": mon, "fecha": fecha,
                "precio_inicio": _a_float(g.get("precio_inicio"), 0.0),
                "precio_max": _a_float(g.get("precio_max"), 0.0),
                "max_subida": round(sub, 6),
                "resultado": str(g.get("resultado") or ("GANADORA_OBJETIVO (>=+10%)" if sub >= OBJETIVO_GANADORA_PCT else "REBOTE_EXITOSO (>=+8%)")),
            }
    return {"ganadoras": sorted(dedup.values(), key=lambda x: (x["fecha"], -_a_float(x["max_subida"]), x["moneda"]))}


# ==============================================================================
# EVALUADOR DE FÓRMULAS EXCEL & INYECCIÓN DE CACHÉ XML (INDEXADO ULTRA-RÁPIDO)
# ==============================================================================
MAX_EVAL_DEPTH = 45
_NUM_OP_RE = re.compile(r"^(>=|<=|<>|>|<|=)\s*(-?\d+(?:\.\d+)?)$")
_CELL_REF_RE = re.compile(r"^\$?([A-Z]+)\$?(\d+)$", re.IGNORECASE)


def _cumple_criterio_excel(val, crit) -> bool:
    if crit is None:
        return val is None
    if isinstance(crit, (int, float)) and not isinstance(crit, bool):
        return isinstance(val, (int, float)) and not isinstance(val, bool) and abs(float(val) - float(crit)) < 1e-9
    s = str(crit).strip()
    m = _NUM_OP_RE.match(s)
    if m:
        op, n = m.group(1), float(m.group(2))
        if val is None or isinstance(val, bool):
            return False
        try:
            v = float(val)
        except Exception:
            return False
        return (
            v >= n - 1e-12 if op == ">=" else
            v <= n + 1e-12 if op == "<=" else
            v > n + 1e-12 if op == ">" else
            v < n + 1e-12 if op == "<" else
            abs(v - n) >= 1e-12 if op == "<>" else
            abs(v - n) < 1e-12
        )
    if s.startswith("<>"):
        return str(val or "") != s[2:]
    if s.endswith("*"):
        return str(val or "").startswith(s[:-1])
    return str(val or "") == s


def _col_to_idx(col_str: str) -> int:
    idx = 0
    for ch in col_str:
        idx = idx * 26 + (ord(ch.upper()) - ord("A") + 1)
    return idx


def _parse_cell_ref(ref: str):
    m = _CELL_REF_RE.match((ref or "").strip())
    return (_col_to_idx(m.group(1)), int(m.group(2))) if m else (None, None)


def _resolve_sheet_and_range(wb, default_ws, range_expr: str):
    expr = (range_expr or "").strip()
    if "!" in expr:
        sh_part, rng_part = expr.split("!", 1)
        sh_name = sh_part.strip("'")
        ws = wb[sh_name] if sh_name in wb.sheetnames else default_ws
    else:
        ws, rng_part = default_ws, expr
    if ":" in rng_part:
        c1, c2 = rng_part.split(":", 1)
        col1, row1 = _parse_cell_ref(c1)
        col2, row2 = _parse_cell_ref(c2)
    else:
        col1, row1 = _parse_cell_ref(rng_part)
        col2, row2 = col1, row1
    return ws, col1, row1, col2, row2


def _resolve_range(wb, default_ws, range_expr: str, ctx: dict, _depth: int = 0, _visiting=None):
    ws, col1, row1, col2, row2 = _resolve_sheet_and_range(wb, default_ws, range_expr)
    if not col1 or not row1:
        return []
    r_end = min(row2 or row1, ws.max_row)
    c_end = min(col2 or col1, ws.max_column)
    rc_key = (ws.title, col1, row1, c_end, r_end)
    range_cache = ctx["ranges"]
    if rc_key in range_cache:
        return range_cache[rc_key]

    cache = ctx["cells"]
    vals = []
    for row in ws.iter_rows(min_row=row1, max_row=r_end, min_col=col1, max_col=c_end):
        for cell in row:
            v = cell.value
            if isinstance(v, str) and v.startswith("=") and _depth < MAX_EVAL_DEPTH:
                key = (ws.title, cell.row, cell.column)
                if key in cache:
                    v = cache[key]
                elif _visiting is None or key not in _visiting:
                    vis = set(_visiting) if _visiting else set()
                    vis.add(key)
                    v = _eval_formula(wb, ws, ctx, v, _depth + 1, vis, _cur_row=cell.row)
                    cache[key] = v
            vals.append(v)

    range_cache[rc_key] = vals
    return vals


def _indices_criterio(vals: list, crit, ctx: dict) -> tuple:
    m_key = (id(vals), str(crit) if crit is not None else None)
    masks = ctx["masks"]
    if m_key in masks:
        return masks[m_key]
    res = tuple(i for i, v in enumerate(vals) if _cumple_criterio_excel(v, crit))
    masks[m_key] = res
    return res


def _intersect_indices(rangos: list, crits: list, ctx: dict):
    if not rangos:
        return ()
    n_min = min(len(r) for r in rangos)
    idx_sets = [_indices_criterio(rangos[0], crits[0], ctx)]
    if len(rangos) == 1:
        return [i for i in idx_sets[0] if i < n_min]
    comun = set(idx_sets[0])
    for p in range(1, len(rangos)):
        comun.intersection_update(_indices_criterio(rangos[p], crits[p], ctx))
        if not comun:
            return ()
    return [i for i in comun if i < n_min]


def _split_args(arg_str: str):
    args, cur, in_q, depth = [], [], False, 0
    for ch in (arg_str or ""):
        if ch == '"':
            in_q = not in_q
            cur.append(ch)
        elif not in_q:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 0:
                args.append("".join(cur).strip())
                cur = []
                continue
            cur.append(ch)
        else:
            cur.append(ch)
    if cur:
        args.append("".join(cur).strip())
    return args


def _encontrar_op_top_level(expr: str, ops: tuple):
    in_q, depth = False, 0
    for i in range(len(expr) - 1, -1, -1):
        ch = expr[i]
        if ch == '"':
            in_q = not in_q
        elif not in_q:
            if ch == ")":
                depth += 1
            elif ch == "(":
                depth -= 1
            elif depth == 0 and ch in ops and i > 0:
                prev = expr[:i].rstrip()
                if prev and prev[-1] not in ("+", "-", "*", "/", "(", ",", "=", "<", ">"):
                    return i, ch
    return -1, None


def _eval_cond(wb, ws, ctx: dict, cond_expr: str, _depth: int = 0, _visiting=None, _cur_row: int = 5) -> bool:
    if _depth > MAX_EVAL_DEPTH:
        return False
    c = (cond_expr or "").strip()
    m = re.match(r"^(.+?)\s*(>=|<=|<>|=|>|<)\s*(.+)$", c)
    if m:
        lv = _eval_token(wb, ws, ctx, m.group(1).strip(), _depth + 1, _visiting, _cur_row=_cur_row)
        rv = _eval_token(wb, ws, ctx, m.group(3).strip(), _depth + 1, _visiting, _cur_row=_cur_row)
        op = m.group(2)
        if isinstance(lv, (int, float)) and not isinstance(lv, bool) and isinstance(rv, (int, float)) and not isinstance(rv, bool):
            a, b = float(lv), float(rv)
            return (a >= b - 1e-12 if op == ">=" else a <= b + 1e-12 if op == "<=" else a > b + 1e-12 if op == ">" else a < b + 1e-12 if op == "<" else abs(a - b) >= 1e-12 if op == "<>" else abs(a - b) < 1e-12)
        sa, sb = str(lv if lv is not None else ""), str(rv if rv is not None else "")
        return sa == sb if op == "=" else (sa != sb if op == "<>" else False)
    return bool(_eval_token(wb, ws, ctx, c, _depth + 1, _visiting, _cur_row=_cur_row))


def _extraer_pares_criterio(wb, ws, ctx, args, start_idx, _depth, _visiting, _cur_row):
    rangos, crits = [], []
    for i in range(start_idx, len(args), 2):
        rangos.append(_resolve_range(wb, ws, args[i], ctx, _depth + 1, _visiting))
        cr = args[i + 1].strip()
        crits.append(cr[1:-1] if (len(cr) >= 2 and cr.startswith('"') and cr.endswith('"')) else _eval_token(wb, ws, ctx, cr, _depth + 1, _visiting, _cur_row=_cur_row))
    return rangos, crits


def _eval_countifs(wb, ws, ctx: dict, raw_args: str, _depth: int = 0, _visiting=None, _cur_row: int = 5) -> int:
    args = _split_args(raw_args)
    if len(args) < 2 or len(args) % 2 != 0:
        return 0
    rangos, crits = _extraer_pares_criterio(wb, ws, ctx, args, 0, _depth, _visiting, _cur_row)
    return len(_intersect_indices(rangos, crits, ctx))


def _eval_sumifs(wb, ws, ctx: dict, raw_args: str, _depth: int = 0, _visiting=None, _cur_row: int = 5) -> float:
    args = _split_args(raw_args)
    if len(args) < 3 or (len(args) - 1) % 2 != 0:
        return 0.0
    sum_vals = _resolve_range(wb, ws, args[0], ctx, _depth + 1, _visiting)
    rangos, crits = _extraer_pares_criterio(wb, ws, ctx, args, 1, _depth, _visiting, _cur_row)
    idxs = _intersect_indices(rangos, crits, ctx)
    n_sum = len(sum_vals)
    acc = sum(float(sum_vals[i]) for i in idxs if i < n_sum and isinstance(sum_vals[i], (int, float)) and not isinstance(sum_vals[i], bool))
    return round(acc, 6)


def _eval_averageifs(wb, ws, ctx: dict, raw_args: str, _depth: int = 0, _visiting=None, _cur_row: int = 5) -> float:
    args = _split_args(raw_args)
    if len(args) < 3 or (len(args) - 1) % 2 != 0:
        return 0.0
    avg_vals = _resolve_range(wb, ws, args[0], ctx, _depth + 1, _visiting)
    rangos, crits = _extraer_pares_criterio(wb, ws, ctx, args, 1, _depth, _visiting, _cur_row)
    idxs = _intersect_indices(rangos, crits, ctx)
    n_avg = len(avg_vals)
    nums = [float(avg_vals[i]) for i in idxs if i < n_avg and isinstance(avg_vals[i], (int, float)) and not isinstance(avg_vals[i], bool)]
    return round(sum(nums) / len(nums), 6) if nums else 0.0


def _eval_token(wb, ws, ctx: dict, tok: str, _depth: int = 0, _visiting=None, _cur_row: int = 5):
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

    cache = ctx["cells"]
    if "!" in t and ":" not in t and "(" not in t:
        target_ws, col, row, _, _ = _resolve_sheet_and_range(wb, ws, t)
        if col and row:
            key = (target_ws.title, row, col)
            if key in cache:
                return cache[key]
            if key in _visiting:
                return 0
            raw = target_ws.cell(row, col).value
            if isinstance(raw, str) and raw.startswith("="):
                vis = set(_visiting)
                vis.add(key)
                val = _eval_formula(wb, target_ws, ctx, raw, _depth + 1, vis, _cur_row=row)
                cache[key] = val
                return val
            return raw

    col, row = _parse_cell_ref(t)
    if col and row:
        key = (ws.title, row, col)
        if key in cache:
            return cache[key]
        if key in _visiting:
            return 0
        raw = ws.cell(row, col).value
        if isinstance(raw, str) and raw.startswith("="):
            vis = set(_visiting)
            vis.add(key)
            val = _eval_formula(wb, ws, ctx, raw, _depth + 1, vis, _cur_row=row)
            cache[key] = val
            return val
        return raw

    if re.match(r"^[A-Za-z0-9_]+\(.*\)$", t) or _encontrar_op_top_level(t, ("+", "-", "*", "/"))[0] != -1:
        return _eval_formula(wb, ws, ctx, "=" + t, _depth + 1, _visiting, _cur_row=_cur_row)
    return t


def _eval_formula(wb, ws, ctx: dict, formula: str, _depth: int = 0, _visiting=None, _cur_row: int = 5):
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

    while body.startswith("(") and body.endswith(")"):
        depth, bal = 0, True
        for i, ch in enumerate(body):
            depth += 1 if ch == "(" else (-1 if ch == ")" else 0)
            if depth == 0 and i < len(body) - 1:
                bal = False
                break
        if bal:
            body = body[1:-1].strip()
        else:
            break

    op_pos, op_ch = _encontrar_op_top_level(body, ("+", "-"))
    if op_pos == -1:
        op_pos, op_ch = _encontrar_op_top_level(body, ("*", "/"))
    if op_pos != -1:
        lv = _eval_formula(wb, ws, ctx, "=" + body[:op_pos].strip(), _depth + 1, _visiting, _cur_row=_cur_row)
        rv = _eval_formula(wb, ws, ctx, "=" + body[op_pos + 1:].strip(), _depth + 1, _visiting, _cur_row=_cur_row)
        if isinstance(lv, (int, float)) and not isinstance(lv, bool) and isinstance(rv, (int, float)) and not isinstance(rv, bool):
            a, b = float(lv), float(rv)
            return round(a + b, 6) if op_ch == "+" else (round(a - b, 6) if op_ch == "-" else (round(a * b, 6) if op_ch == "*" else (round(a / b, 6) if b != 0 else 0)))
        return 0

    up = body.upper()
    if up.startswith("ROUND(") and body.endswith(")"):
        args = _split_args(body[6:-1])
        if len(args) >= 2:
            val = _eval_formula(wb, ws, ctx, "=" + args[0], _depth + 1, _visiting, _cur_row=_cur_row)
            dig = int(_a_float(_eval_token(wb, ws, ctx, args[1], _depth + 1, _visiting, _cur_row=_cur_row), 0))
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                return round(float(val), dig)
        return 0
    if up.startswith("ROW(") and body.endswith(")"):
        inner = body[4:-1].strip()
        return _cur_row if not inner else (_parse_cell_ref(inner)[1] or _cur_row)
    if up.startswith("IFERROR(") and body.endswith(")"):
        args = _split_args(body[8:-1])
        if len(args) >= 2:
            val = _eval_formula(wb, ws, ctx, "=" + args[0], _depth + 1, _visiting, _cur_row=_cur_row)
            return _eval_token(wb, ws, ctx, args[1], _depth + 1, _visiting, _cur_row=_cur_row) if (val is None or (isinstance(val, float) and (math.isnan(val) or math.isinf(val)))) else val
        return 0
    if up.startswith("IF(") and body.endswith(")"):
        args = _split_args(body[3:-1])
        if len(args) >= 2:
            cond = args[0].strip()
            cu = cond.upper()
            if cu.startswith("OR(") and cond.endswith(")"):
                cond_ok = any(_eval_cond(wb, ws, ctx, s, _depth + 1, _visiting, _cur_row=_cur_row) for s in _split_args(cond[3:-1]))
            elif cu.startswith("AND(") and cond.endswith(")"):
                cond_ok = all(_eval_cond(wb, ws, ctx, s, _depth + 1, _visiting, _cur_row=_cur_row) for s in _split_args(cond[4:-1]))
            else:
                cond_ok = _eval_cond(wb, ws, ctx, cond, _depth + 1, _visiting, _cur_row=_cur_row)
            return _eval_token(wb, ws, ctx, (args[1] if cond_ok else (args[2] if len(args) >= 3 else "0")).strip(), _depth + 1, _visiting, _cur_row=_cur_row)
        return 0
    if up.startswith("COUNTIFS(") and body.endswith(")"):
        return _eval_countifs(wb, ws, ctx, body[9:-1], _depth + 1, _visiting, _cur_row=_cur_row)
    if up.startswith("COUNTIF(") and body.endswith(")"):
        args = _split_args(body[8:-1])
        if len(args) == 2:
            vals = _resolve_range(wb, ws, args[0], ctx, _depth + 1, _visiting)
            cr = args[1].strip()
            crit = cr[1:-1] if (len(cr) >= 2 and cr.startswith('"') and cr.endswith('"')) else _eval_token(wb, ws, ctx, cr, _depth + 1, _visiting, _cur_row=_cur_row)
            return len(_indices_criterio(vals, crit, ctx))
        return 0
    if up.startswith("AVERAGEIFS(") and body.endswith(")"):
        return _eval_averageifs(wb, ws, ctx, body[11:-1], _depth + 1, _visiting, _cur_row=_cur_row)
    if up.startswith("AVERAGEIF(") and body.endswith(")"):
        args = _split_args(body[10:-1])
        if len(args) >= 2:
            rng_vals = _resolve_range(wb, ws, args[0], ctx, _depth + 1, _visiting)
            cr = args[1].strip()
            crit = cr[1:-1] if (len(cr) >= 2 and cr.startswith('"') and cr.endswith('"')) else _eval_token(wb, ws, ctx, cr, _depth + 1, _visiting, _cur_row=_cur_row)
            avg_vals = _resolve_range(wb, ws, args[2] if len(args) >= 3 else args[0], ctx, _depth + 1, _visiting)
            idxs = _indices_criterio(rng_vals, crit, ctx)
            n_avg = len(avg_vals)
            nums = [float(avg_vals[i]) for i in idxs if i < n_avg and isinstance(avg_vals[i], (int, float)) and not isinstance(avg_vals[i], bool)]
            return round(sum(nums) / len(nums), 6) if nums else 0
        return 0
    if up.startswith("SUMIFS(") and body.endswith(")"):
        return _eval_sumifs(wb, ws, ctx, body[7:-1], _depth + 1, _visiting, _cur_row=_cur_row)
    if up.startswith("SUM(") and body.endswith(")"):
        vals = _resolve_range(wb, ws, body[4:-1], ctx, _depth + 1, _visiting)
        return round(sum(float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)), 6)
    if up.startswith("AVERAGE(") and body.endswith(")"):
        vals = _resolve_range(wb, ws, body[8:-1], ctx, _depth + 1, _visiting)
        nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        return round(sum(nums) / len(nums), 6) if nums else 0

    return _eval_token(wb, ws, ctx, body, _depth + 1, _visiting, _cur_row=_cur_row)


def inyectar_cache_formulas_xlsx(ruta_xlsx: str, wb=None):
    if not os.path.exists(ruta_xlsx):
        return
    try:
        if wb is None:
            wb = openpyxl.load_workbook(ruta_xlsx, data_only=False)
    except Exception:
        return

    ctx = {"cells": {}, "ranges": {}, "masks": {}}
    evaluados_por_hoja = defaultdict(dict)
    for sh_name in wb.sheetnames:
        ws = wb[sh_name]
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                val = cell.value
                if isinstance(val, str) and val.startswith("="):
                    r, c = cell.row, cell.column
                    key = (sh_name, r, c)
                    res = ctx["cells"][key] if key in ctx["cells"] else _eval_formula(wb, ws, ctx, val, 0, {key}, _cur_row=r)
                    ctx["cells"][key] = res
                    evaluados_por_hoja[sh_name][f"{get_column_letter(c)}{r}"] = res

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
        for rel in ET.parse(rels_xml_path).getroot():
            rid, target = rel.attrib.get("Id"), rel.attrib.get("Target", "").lstrip("/")
            if rid and target:
                rid_to_target[rid] = os.path.normpath(os.path.join(tmp_dir, target if target.startswith("xl/") else "xl/" + target))

        ns_r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        sheet_to_path = {
            sh_el.attrib.get("name"): rid_to_target[sh_el.attrib.get(f"{{{ns_r}}}id")]
            for sh_el in ET.parse(wb_xml_path).getroot().findall(f".//{{{ns_main}}}sheet")
            if sh_el.attrib.get("name") and sh_el.attrib.get(f"{{{ns_r}}}id") in rid_to_target
        }

        for sh_name, celdas_map in evaluados_por_hoja.items():
            xml_path = sheet_to_path.get(sh_name)
            if not xml_path or not os.path.exists(xml_path):
                continue
            stree = ET.parse(xml_path)
            for c_el in stree.getroot().findall(f".//{{{ns_main}}}c"):
                ref = c_el.attrib.get("r")
                if ref not in celdas_map:
                    continue
                val_calc = celdas_map[ref]
                v_el = c_el.find(f"{{{ns_main}}}v") or ET.SubElement(c_el, f"{{{ns_main}}}v")
                if isinstance(val_calc, (int, float)) and not isinstance(val_calc, bool):
                    c_el.attrib.pop("t", None)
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
                    zout.write(full_p, os.path.relpath(full_p, tmp_dir))
        shutil.move(tmp_zip, ruta_xlsx)
    except Exception:
        pass
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


# ==============================================================================
# CONSTRUCCIÓN COMPLETA DE LAS 7 HOJAS
# ==============================================================================
def estilizar_cabecera(ws, titulo: str, subtitulo: str, max_cols: int):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_cols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_cols)
    c1 = ws.cell(1, 1, titulo)
    c1.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    c1.fill = PatternFill("solid", fgColor="1B2A4A")
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24
    c2 = ws.cell(2, 1, subtitulo)
    c2.font = Font(name="Calibri", size=9, italic=True, color="E2E8F0")
    c2.fill = PatternFill("solid", fgColor="2C3E50")
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 8


def estilizar_fila_headers(ws, row_idx: int, headers: list, fill_hex="243B53"):
    fill_hdr = PatternFill("solid", fgColor=fill_hex)
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.row_dimensions[row_idx].height = 24
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row_idx, idx, h)
        cell.font, cell.fill, cell.border = font_hdr, fill_hdr, borde
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def estilizar_seccion_banner(ws, row_idx: int, texto: str, max_cols: int):
    ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=max_cols)
    c = ws.cell(row_idx, 1, texto)
    c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="1E3A5F")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row_idx].height = 21


def _generar_lista_periodos_dinamica(registros: list, periodo_actual: str) -> list:
    periodos_set = {str(r.get("periodo") or "")[:7] for r in registros if re.match(r"^\d{4}-\d{2}$", str(r.get("periodo") or "")[:7])}
    if re.match(r"^\d{4}-\d{2}$", periodo_actual):
        periodos_set.add(periodo_actual)
    if not periodos_set:
        periodos_set = {"2026-10", "2026-11", "2026-12"}
    return [(p, _formatear_nombre_mes(p)) for p in sorted(periodos_set)]


def _orden_clave_estado_t2(estado: str):
    m = re.match(r"^EN_SEGUIMIENTO_30D\s*\(Día\s+(\d+)/30\)$", estado)
    return (0, int(m.group(1)), estado) if m else (1, 0, estado)


def construir_workbook_7_hojas(ruta_xlsx: str, registros: list, activas_list: list, graduadas_list: list, precios_vivos: dict, btc_ctx: str, ahora_str: str, periodo_actual: str, mtf_cache: dict = None):
    mtf_cache = mtf_cache or {}
    wb = openpyxl.Workbook()
    ws_1 = wb.active
    ws_1.title = "1_RESUMEN_MENSUAL_IA"
    ws_2 = wb.create_sheet("2_RADAR_ACTIVO_IA")
    ws_3 = wb.create_sheet("3_REGISTRO_MAESTRO")
    ws_4 = wb.create_sheet("4_RANKING_MONEDAS")
    ws_5 = wb.create_sheet("5_AUDITORIA_SETUPS")
    ws_6 = wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")
    ws_7 = wb.create_sheet("7_SEGUIMIENTO_GRADUADAS_30D")

    font_reg_9 = Font(name="Calibri", size=9, color="0F172A")
    font_reg_10 = Font(name="Calibri", size=10)
    font_bold_10 = Font(name="Calibri", size=10, bold=True)
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_roja = PatternFill("solid", fgColor="FEE2E2")
    fill_amar = PatternFill("solid", fgColor="FEF3C7")
    fill_verd = PatternFill("solid", fgColor="DCFCE7")
    fill_total = PatternFill("solid", fgColor="E2E8F0")
    align_center = Alignment(horizontal="center")
    thin = Side(border_style="thin", color="CBD5E1")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    max_ref_row = max(len(registros) + 4, 5)

    # HOJA 3: 3_REGISTRO_MAESTRO
    headers_3 = [
        "ID", "Fecha", "Período (AAAA-MM)", "Nombre Mes", "Hora", "Moneda",
        "Catalogación", "Etapa / Blindaje", "Precio Inicial ($)", "Var. 24h Detec. (%)",
        "Vol. 1h (x)", "Taker Buy (%)", "Contexto BTC", "Precio Máximo ($)",
        "Máx. Subida (%)", "Máx. Caída DD (%)", "Tiempo al Pico (h)", "Orden Movimiento",
        "Retorno 24h (%)", "Retorno 48h (%)", "Estructura 1D", "Fibonacci",
        "RSI 1h", "Resultado Auditado", "¿Pasó a Pre-Exp / Gan?", "¿Operada Trader?",
        "Origen Dato", "Filtro Caída Libre", "Filtro Falso Verde", "Recurrencia Moneda",
        "Recurrencia >= 3 (Ley 1)", "Escalada Color (🟢->🟡->🔴)",
        "Clasificación Potencial Verde", "Entrega a Pre-Explosión (Ley 1)",
        "Confluencia Cazador + Pre-Exp", "Motivo / Diagnóstico 6 Leyes",
        "Ventana Tiempo Subida (Similitud)"
    ]
    estilizar_cabecera(ws_3, "CAZADOR TÁCTICO • REGISTRO MAESTRO UNIFICADO (TELEGRAM HISTÓRICO + AUDITORÍA MULTI-TF BINANCE)", f"Base única consolidada, deduplicada y auditada ({len(registros):,} señales únicas • Actualizado: {ahora_str} ART • BTC: {btc_ctx}).", len(headers_3))
    estilizar_fila_headers(ws_3, 4, headers_3)
    ws_3.freeze_panes = "G5"
    ws_3.auto_filter.ref = f"A4:{get_column_letter(len(headers_3))}4"

    for idx, r in enumerate(registros, start=1):
        fila = 4 + idx
        cat = str(r.get("catalogacion") or "VERDE").upper()
        vals = [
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
            r.get("motivo_6_leyes"), r.get("ventana_subida"),
        ]
        es_par = (idx % 2 == 0)
        for c_i, v in enumerate(vals, start=1):
            c = ws_3.cell(fila, c_i, v)
            c.border = borde
            c.font = font_reg_9
            if c_i == 7:
                c.fill = fill_roja if cat == "ROJA" else (fill_amar if cat == "AMARILLA" else fill_verd)
                c.alignment = align_center
            elif es_par:
                c.fill = fill_zebra
            if c_i in (9, 14):
                c.number_format = "0.000000"
            elif c_i in (15, 16) or (c_i in (19, 20) and isinstance(v, (int, float))):
                c.number_format = "0.00%"

    # HOJA 1: 1_RESUMEN_MENSUAL_IA
    meses_filas = _generar_lista_periodos_dinamica(registros, periodo_actual)
    estilizar_cabecera(ws_1, "CAZADOR TÁCTICO • PANEL EJECUTIVO & RESUMEN MENSUAL IA (MULTI-TEMPORALIDAD + AUDITORÍA 30D)", f"Consolidación automática de '3_REGISTRO_MAESTRO' ({len(registros):,} señales únicas auditadas). Cambiá el período en B4 para inspeccionar cualquier mes.", 16)
    ws_1.freeze_panes = "A5"

    c_lbl = ws_1.cell(4, 1, "MES SELECCIONADO:")
    c_lbl.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c_lbl.fill = PatternFill("solid", fgColor="1E3A5F")
    c_lbl.alignment = Alignment(horizontal="center", vertical="center")

    c_sel = ws_1.cell(4, 2, periodo_actual)
    c_sel.font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    c_sel.fill = PatternFill("solid", fgColor="FEF3C7")
    c_sel.alignment = Alignment(horizontal="center", vertical="center")
    c_sel.border = borde

    fila_ini_mes, fila_fin_mes, fila_tot_mes = 11, 10 + len(meses_filas), 11 + len(meses_filas)
    dv_mes = DataValidation(type="list", formula1=f"=$A${fila_ini_mes}:$A${fila_fin_mes}", allow_blank=False)
    ws_1.add_data_validation(dv_mes)
    dv_mes.add(c_sel)

    ws_1.merge_cells("C4:P4")
    c_hint = ws_1.cell(4, 3, "◄ Seleccioná el período en B4 (desplegable) para actualizar dinámicamente los KPI y el desglose por color.")
    c_hint.font = Font(name="Calibri", size=9, italic=True, color="334155")
    c_hint.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_1.row_dimensions[4].height = 22
    ws_1.row_dimensions[5].height = 8

    kpis_def = [
        (1, "SEÑALES DEL MES", f"=COUNTIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4)", "#,##0"),
        (3, "VERDES DEL MES", f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\")", "#,##0"),
        (5, "SUBIDA MÁX. PROM.", f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row}),0)", "0.00%"),
        (7, "CAÍDA DD PROM.", f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$P$5:$P${max_ref_row}),0)", "0.00%"),
        (9, "TIEMPO PICO PROM.", f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$Q$5:$Q${max_ref_row}),0)", "0.0"),
        (11, "SUBIÓ 1° (%)", f"=IF(A7=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$R$5:$R${max_ref_row},\"SUBIÓ PRIMERO\")/A7)", "0.00%"),
        (13, "EFECTIVIDAD >= +8%", f"=IF(A7=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/A7)", "0.00%"),
        (15, "PASARON PRE-EXP / GAN", f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$Y$5:$Y${max_ref_row},\"SÍ*\")", "#,##0"),
    ]
    ws_1.row_dimensions[6].height = 20
    ws_1.row_dimensions[7].height = 24
    for col_start, titulo_kpi, formula_kpi, num_fmt in kpis_def:
        ws_1.merge_cells(start_row=6, start_column=col_start, end_row=6, end_column=col_start + 1)
        ws_1.merge_cells(start_row=7, start_column=col_start, end_row=7, end_column=col_start + 1)
        h_cell = ws_1.cell(6, col_start, titulo_kpi)
        h_cell.font, h_cell.fill, h_cell.alignment = Font(name="Calibri", size=9, bold=True, color="FFFFFF"), PatternFill("solid", fgColor="243B53"), Alignment(horizontal="center", vertical="center")
        v_cell = ws_1.cell(7, col_start, formula_kpi)
        v_cell.font, v_cell.fill, v_cell.alignment, v_cell.number_format = Font(name="Calibri", size=12, bold=True, color="0F172A"), PatternFill("solid", fgColor="F1F5F9"), Alignment(horizontal="center", vertical="center"), num_fmt
        for cc in (col_start, col_start + 1):
            ws_1.cell(6, cc).border = borde
            ws_1.cell(7, cc).border = borde
    ws_1.row_dimensions[8].height = 10

    estilizar_seccion_banner(ws_1, 9, f"1. TABLA MAESTRA MENSUAL DE DATOS REALES (EVOLUCIÓN HISTÓRICA {meses_filas[0][1].upper()} – {meses_filas[-1][1].upper()})", 16)
    estilizar_fila_headers(ws_1, 10, ["Período", "Mes", "Total Señales", "Verdes", "Amarillas", "Rojas", "% Verdes", "Subida Máx. Prom.", "Caída DD Prom.", "Tiempo Pico Prom.", "Subió 1° (%)", "Vol. 1h Prom.", "Taker Buy Prom.", "Señales >= +8%", "Tasa Éxito >= +8%", "Pasaron Pre-Exp / Gan"])

    for idx, (per, nom_m) in enumerate(meses_filas, start=1):
        fila = 10 + idx
        ws_1.cell(fila, 1, per)
        ws_1.cell(fila, 2, nom_m)
        ws_1.cell(fila, 3, f"=COUNTIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila})")
        ws_1.cell(fila, 4, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\")")
        ws_1.cell(fila, 5, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"AMARILLA\")")
        ws_1.cell(fila, 6, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"ROJA\")")
        ws_1.cell(fila, 7, f"=IF(C{fila}=0,0,D{fila}/C{fila})").number_format = "0.00%"
        ws_1.cell(fila, 8, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row}),0)").number_format = "0.00%"
        ws_1.cell(fila, 9, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$P$5:$P${max_ref_row}),0)").number_format = "0.00%"
        ws_1.cell(fila, 10, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$Q$5:$Q${max_ref_row}),0)").number_format = "0.0"
        ws_1.cell(fila, 11, f"=IF(C{fila}=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$R$5:$R${max_ref_row},\"SUBIÓ PRIMERO\")/C{fila})").number_format = "0.00%"
        ws_1.cell(fila, 12, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$K$5:$K${max_ref_row}),0)").number_format = "0.00"
        ws_1.cell(fila, 13, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$L$5:$L${max_ref_row}),0)").number_format = "0.0"
        ws_1.cell(fila, 14, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")")
        ws_1.cell(fila, 15, f"=IF(C{fila}=0,0,N{fila}/C{fila})").number_format = "0.00%"
        ws_1.cell(fila, 16, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$Y$5:$Y${max_ref_row},\"SÍ*\")")
        for c_i in range(1, 17):
            ws_1.cell(fila, c_i).border = borde
            ws_1.cell(fila, c_i).font = font_reg_10

    ws_1.cell(fila_tot_mes, 1, "ACUM.")
    ws_1.cell(fila_tot_mes, 2, "TOTAL HISTÓRICO")
    for col_s in (3, 4, 5, 6, 14, 16):
        col_let = get_column_letter(col_s)
        ws_1.cell(fila_tot_mes, col_s, f"=SUM({col_let}{fila_ini_mes}:{col_let}{fila_fin_mes})")
    ws_1.cell(fila_tot_mes, 7, f"=IF(C{fila_tot_mes}=0,0,D{fila_tot_mes}/C{fila_tot_mes})").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 8, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!O5:O{max_ref_row}),0)").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 9, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!P5:P{max_ref_row}),0)").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 10, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!Q5:Q{max_ref_row}),0)").number_format = "0.0"
    ws_1.cell(fila_tot_mes, 11, f"=IF(C{fila_tot_mes}=0,0,COUNTIF('3_REGISTRO_MAESTRO'!R5:R{max_ref_row},\"SUBIÓ PRIMERO\")/C{fila_tot_mes})").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 12, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!K5:K{max_ref_row}),0)").number_format = "0.00"
    ws_1.cell(fila_tot_mes, 13, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!L5:L{max_ref_row}),0)").number_format = "0.0"
    ws_1.cell(fila_tot_mes, 15, f"=IF(C{fila_tot_mes}=0,0,N{fila_tot_mes}/C{fila_tot_mes})").number_format = "0.00%"
    for c_i in range(1, 17):
        cell = ws_1.cell(fila_tot_mes, c_i)
        cell.border, cell.fill, cell.font = borde, fill_total, font_bold_10

    ws_1.row_dimensions[fila_tot_mes + 1].height = 10
    fila_banner_b2 = fila_tot_mes + 2
    fila_hdr_b2 = fila_banner_b2 + 1
    fila_ini_b2, fila_fin_b2, fila_tot_b2 = fila_hdr_b2 + 1, fila_hdr_b2 + 3, fila_hdr_b2 + 4

    estilizar_seccion_banner(ws_1, fila_banner_b2, "2. DESGLOSE POR CATALOGACIÓN DEL MES SELECCIONADO EN B4 (CALIBRACIÓN DE COLORES)", 9)
    estilizar_fila_headers(ws_1, fila_hdr_b2, ["Catalogación", "Cant. Señales", "% del Mes", "Subida Máx. Prom.", "Caída DD Prom.", "Tiempo Pico Prom.", "Vol. 1h Prom.", "Señales >= +8%", "Tasa >= +8%"])
    for idx, cat_lbl in enumerate(["VERDE", "AMARILLA", "ROJA"]):
        fila = fila_ini_b2 + idx
        ws_1.cell(fila, 1, cat_lbl)
        ws_1.cell(fila, 2, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},A{fila})")
        ws_1.cell(fila, 3, f"=IF($B${fila_tot_b2}=0,0,B{fila}/$B${fila_tot_b2})").number_format = "0.00%"
        ws_1.cell(fila, 4, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},'3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},A{fila}),0)").number_format = "0.00%"
        ws_1.cell(fila, 5, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$P$5:$P${max_ref_row},'3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},A{fila}),0)").number_format = "0.00%"
        ws_1.cell(fila, 6, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$Q$5:$Q${max_ref_row},'3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},A{fila}),0)").number_format = "0.0"
        ws_1.cell(fila, 7, f"=IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$K$5:$K${max_ref_row},'3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},A{fila}),0)").number_format = "0.00"
        ws_1.cell(fila, 8, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")")
        ws_1.cell(fila, 9, f"=IF(B{fila}=0,0,H{fila}/B{fila})").number_format = "0.00%"
        for c_i in range(1, 10):
            cell = ws_1.cell(fila, c_i)
            cell.border, cell.font = borde, font_reg_10
            if c_i == 1:
                cell.fill = fill_verd if cat_lbl == "VERDE" else (fill_amar if cat_lbl == "AMARILLA" else fill_roja)

    ws_1.cell(fila_tot_b2, 1, "TOTAL MES")
    ws_1.cell(fila_tot_b2, 2, f"=SUM(B{fila_ini_b2}:B{fila_fin_b2})")
    ws_1.cell(fila_tot_b2, 3, f"=SUM(C{fila_ini_b2}:C{fila_fin_b2})").number_format = "0.00%"
    ws_1.cell(fila_tot_b2, 4, "=E7").number_format = "0.00%"
    ws_1.cell(fila_tot_b2, 5, "=G7").number_format = "0.00%"
    ws_1.cell(fila_tot_b2, 6, "=I7").number_format = "0.0"
    ws_1.cell(fila_tot_b2, 7, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},$B$4,'3_REGISTRO_MAESTRO'!$K$5:$K${max_ref_row}),0)").number_format = "0.00"
    ws_1.cell(fila_tot_b2, 8, f"=SUM(H{fila_ini_b2}:H{fila_fin_b2})")
    ws_1.cell(fila_tot_b2, 9, f"=IF(B{fila_tot_b2}=0,0,H{fila_tot_b2}/B{fila_tot_b2})").number_format = "0.00%"
    for c_i in range(1, 10):
        cell = ws_1.cell(fila_tot_b2, c_i)
        cell.border, cell.fill, cell.font = borde, fill_total, font_bold_10

    ws_1.row_dimensions[fila_tot_b2 + 1].height = 10
    fila_banner_b3 = fila_tot_b2 + 2
    fila_hdr_b3 = fila_banner_b3 + 1
    estilizar_seccion_banner(ws_1, fila_banner_b3, "3. DICTAMEN ASISTENTE IA • QUÉ MONEDAS TIENEN POTENCIAL REAL Y QUÉ DATO DEL GRÁFICO LO CONFIRMA", 16)
    ws_1.merge_cells(start_row=fila_hdr_b3, start_column=4, end_row=fila_hdr_b3, end_column=12)
    ws_1.merge_cells(start_row=fila_hdr_b3, start_column=13, end_row=fila_hdr_b3, end_column=16)
    headers_1_b3 = {1: "Moneda", 2: "Veredicto IA", 3: "Prob. IA %", 4: "Dato Gráfico Confirmatorio (1D / 4H / 1H / 15M / OB)", 13: "Destino Operativo"}
    ws_1.row_dimensions[fila_hdr_b3].height = 24
    for col_i in range(1, 17):
        c = ws_1.cell(fila_hdr_b3, col_i, headers_1_b3.get(col_i))
        c.font, c.fill, c.border, c.alignment = Font(name="Calibri", size=10, bold=True, color="FFFFFF"), PatternFill("solid", fgColor="243B53"), borde, Alignment(horizontal="center", vertical="center")

    top_dictamen = (graduadas_list + activas_list)[:16]
    pendientes_t3 = []
    for item in top_dictamen:
        mon_t3 = item.get("moneda", "")
        if not mon_t3:
            continue
        if mon_t3 in mtf_cache:
            mtf_t3 = mtf_cache[mon_t3]
            item.update({k: mtf_t3[k] for k in ("estructura_1d", "fib_30d", "compresion_4h", "rsi_1h", "vol_ratio_1h", "ob_ratio")})
            if item.get("graduada"):
                item["prob_ia"] = calcular_probabilidad_real_ficha(item)
        elif str(item.get("estructura_1d") or "1d") == "1d" and abs(_a_float(item.get("rsi_1h"), 50.0) - 50.0) < 0.05:
            p_ref_t3 = _a_float(precios_vivos.get(mon_t3), default=_a_float(item.get("precio_actual"), 0.0))
            if p_ref_t3 > 0:
                pendientes_t3.append((item, mon_t3, p_ref_t3))

    if pendientes_t3:
        with ThreadPoolExecutor(max_workers=12) as ex_t3:
            futs_t3 = {ex_t3.submit(analizar_multi_tf, f"{mon_t3}USDT", p_ref_t3): item for item, mon_t3, p_ref_t3 in pendientes_t3}
            for fut in as_completed(futs_t3):
                it = futs_t3[fut]
                try:
                    mtf_t3 = fut.result()
                    if mtf_t3:
                        it.update({k: mtf_t3[k] for k in ("estructura_1d", "fib_30d", "compresion_4h", "rsi_1h", "vol_ratio_1h", "ob_ratio")})
                        if it.get("graduada"):
                            it["prob_ia"] = calcular_probabilidad_real_ficha(it)
                except Exception:
                    continue

    for idx, item in enumerate(top_dictamen, start=1):
        fila = fila_hdr_b3 + idx
        ws_1.merge_cells(start_row=fila, start_column=4, end_row=fila, end_column=12)
        ws_1.merge_cells(start_row=fila, start_column=13, end_row=fila, end_column=16)
        prob_v = _a_float(item.get("prob_ia"), 50.0)
        veredicto = "✅ CON POTENCIAL (GRADUADA >=90%)" if (item.get("graduada") or prob_v >= UMBRAL_PROB_GRADUACION) else ("🌱 POTENCIAL EN MADURACIÓN" if prob_v >= 75.0 else "⏳ SIN CONFIRMACIÓN AÚN (VIGILANCIA 30D)")
        dato_graf = f"Est: {item.get('estructura_1d', '1d')} | Fib: {_a_float(item.get('fib_30d'), 0.5):.2f} | Comp 4H: {_a_float(item.get('compresion_4h'), 1.0):.2f}x | RSI 1h: {_a_float(item.get('rsi_1h'), 50.0):.1f} | Vol 1h: {_a_float(item.get('vol_ratio_1h'), 1.0):.2f}x | OB: {_a_float(item.get('ob_ratio'), 1.0):.2f}x"
        ws_1.cell(fila, 1, item.get("moneda", ""))
        ws_1.cell(fila, 2, veredicto)
        ws_1.cell(fila, 3, round(prob_v / 100.0, 3)).number_format = "0.0%"
        ws_1.cell(fila, 4, dato_graf)
        ws_1.cell(fila, 13, item.get("accion_matriz", ""))
        for c_i in range(1, 17):
            cell = ws_1.cell(fila, c_i)
            cell.border, cell.font = borde, font_reg_9
            if idx % 2 == 0:
                cell.fill = fill_zebra

    # HOJA 2: 2_RADAR_ACTIVO_IA
    headers_2 = ["MONEDA", "ETAPA", "BLINDAJE %", "PRECIO INICIO", "PRECIO ACTUAL", "AVANCE SEQ %", "ESTRUCTURA 1D", "VENTANA SIMILITUD", "STOP SUGERIDO %", "ACCIÓN MATRIZ", "DICTAMEN ASISTENTE IA"]
    estilizar_cabecera(ws_2, "ASISTENTE IA • ETAPA 1 CAZADOR TÁCTICO (SEGUIMIENTO 30 DÍAS & GRADUACIÓN >= 90%)", f"Diagnóstico Global IA ({ahora_str} ART): Base histórica de {len(registros):,} señales auditadas | Seguimiento obligatorio 30 días | Graduación >= 90% | Stop óptimo: -3.5%.", len(headers_2))
    estilizar_fila_headers(ws_2, 4, headers_2)
    ws_2.freeze_panes = "A5"
    ws_2.auto_filter.ref = f"A4:{get_column_letter(len(headers_2))}4"

    combinadas_radar = [g for g in graduadas_list if int(_a_float(g.get("dias_radar"), 0)) < DIAS_SEGUIMIENTO_OBLIGATORIO and not g.get("ciclo_30d_completado")] + [a for a in activas_list if int(_a_float(a.get("dias_radar"), 0)) < DIAS_SEGUIMIENTO_OBLIGATORIO]
    for idx, item in enumerate(combinadas_radar, start=1):
        fila = 4 + idx
        mon = item.get("moneda", "")
        etapa_m = _etapa_radar_masculina(item.get("catalogacion", "ROJA"))
        p_ini = _a_float(item.get("precio_inicio"), 0.0)
        p_act = _a_float(precios_vivos.get(mon), default=_a_float(item.get("precio_actual"), p_ini))
        if p_act <= 0 and p_ini > 0:
            p_act = p_ini
        vals = [mon, etapa_m, round(_a_float(item.get("prob_ia"), 50.0) / 100.0, 3), p_ini, p_act, f"=IF(D{fila}>0,(E{fila}-D{fila})/D{fila},0)", item.get("estructura_1d", "1d"), item.get("ventana", "2-4 días"), STOP_OPTIMO_CALIBRADO, item.get("accion_matriz", ""), item.get("dictamen", "")]
        for c_i, v in enumerate(vals, start=1):
            c = ws_2.cell(fila, c_i, v)
            c.border, c.font = borde, font_reg_9
            if c_i == 2:
                c.fill = fill_roja if etapa_m == "ROJO" else (fill_amar if etapa_m == "AMARILLO" else fill_verd)
                c.alignment = align_center
            elif idx % 2 == 0:
                c.fill = fill_zebra
            if c_i == 3:
                c.number_format = "0.0%"
            elif c_i in (4, 5):
                c.number_format = "0.000000"
            elif c_i in (6, 9):
                c.number_format = "0.00%"

    # HOJA 4: 4_RANKING_MONEDAS
    headers_4 = ["N°", "Moneda", "Rep. Históricas", f"Rep. {periodo_actual}", "Veces VERDE", "Veces AMARILLA", "Veces ROJA", "% Verdes", "1ª Aparición", "Última Aparición", "Mejor Subida (%)", "Peor Caída DD (%)", "Tiempo Prom. Pico (h)", "Veces Subió 1°", "Rebotes >= +8%", "Catalogación Dominante", "Diagnóstico / Prioridad", "Recurrencia >= 3 (Ley 1)", "Escalada Color (🟢->🟡->🔴)", "Señales Verde Limpias", "Confluencia Pre-Exp", "Pase a Pre-Explosión Verde"]
    estilizar_cabecera(ws_4, "CAZADOR TÁCTICO • RANKING MAESTRO DE MONEDAS ÚNICAS (ACUMULADO HISTÓRICO)", "Métricas 100% dinámicas vinculadas a '3_REGISTRO_MAESTRO'. Ordenadas por recurrencia histórica para identificar los mejores runners.", len(headers_4))
    estilizar_fila_headers(ws_4, 4, headers_4)
    ws_4.freeze_panes = "A5"
    ws_4.auto_filter.ref = f"A4:{get_column_letter(len(headers_4))}4"

    por_mon = defaultdict(list)
    for r in registros:
        por_mon[r["moneda"]].append(r)

    for idx, (mon, items) in enumerate(sorted(por_mon.items(), key=lambda kv: (-len(kv[1]), -max(_a_float(x.get("max_subida")) for x in kv[1]), kv[0])), start=1):
        fila = 4 + idx
        fechas = sorted(x["fecha"] for x in items if x.get("fecha"))
        ws_4.cell(fila, 1, f"=IF(B{fila}=\"\",\"\",ROW()-4)")
        ws_4.cell(fila, 2, mon)
        ws_4.cell(fila, 3, f"=IF(B{fila}=\"\",\"\",COUNTIF('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila}))")
        ws_4.cell(fila, 4, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},'1_RESUMEN_MENSUAL_IA'!$B$4))")
        ws_4.cell(fila, 5, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\"))")
        ws_4.cell(fila, 6, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"AMARILLA\"))")
        ws_4.cell(fila, 7, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"ROJA\"))")
        ws_4.cell(fila, 8, f"=IF(OR(B{fila}=\"\",C{fila}=0),\"\",E{fila}/C{fila})").number_format = "0.00%"
        ws_4.cell(fila, 9, fechas[0] if fechas else "")
        ws_4.cell(fila, 10, fechas[-1] if fechas else "")
        ws_4.cell(fila, 11, round(max(_a_float(x.get("max_subida")) for x in items), 4)).number_format = "0.00%"
        ws_4.cell(fila, 12, round(min(_a_float(x.get("max_dd")) for x in items), 4)).number_format = "0.00%"
        ws_4.cell(fila, 13, f"=IF(OR(B{fila}=\"\",C{fila}=0),\"\",IFERROR(AVERAGEIFS('3_REGISTRO_MAESTRO'!$Q$5:$Q${max_ref_row},'3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila}),0))").number_format = "0.0"
        ws_4.cell(fila, 14, f"=IF(OR(B{fila}=\"\",C{fila}=0),\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$R$5:$R${max_ref_row},\"SUBIÓ PRIMERO\"))")
        ws_4.cell(fila, 15, f"=IF(OR(B{fila}=\"\",C{fila}=0),\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\"))")
        ws_4.cell(fila, 16, f"=IF(OR(B{fila}=\"\",C{fila}=0),\"\",IF(AND(E{fila}>=F{fila},E{fila}>=G{fila}),\"VERDE\",IF(F{fila}>=G{fila},\"AMARILLA\",\"ROJA\")))")
        ws_4.cell(fila, 17, f"=IF(OR(B{fila}=\"\",C{fila}=0),\"\",IF(AND(K{fila}>=0.08,N{fila}>=1),\"RUNNER VALIDADO\",\"SEGUIMIENTO\"))")
        ws_4.cell(fila, 18, f"=IF(B{fila}=\"\",\"\",IF(C{fila}>=3,\"SI\",\"NO\"))")
        ws_4.cell(fila, 19, f"=IF(B{fila}=\"\",\"\",IF(G{fila}>=1,\"SI (ROJA)\",IF(F{fila}>=1,\"PARCIAL (AMARILLA)\",\"NO (SOLO VERDE)\")))")
        ws_4.cell(fila, 20, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"<>DESCARTADA_MALEZA\"))")
        ws_4.cell(fila, 21, f"=IF(B{fila}=\"\",\"\",IF(COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"SÍ*\")>0,\"SÍ\",\"NO\"))")
        ws_4.cell(fila, 22, f"=IF(B{fila}=\"\",\"\",IF(COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"APROBADA_A_PRE_EXPLOSION\")>0,\"GRADUADA\",\"EN PROCESO\"))")
        for c_i in range(1, 23):
            cell = ws_4.cell(fila, c_i)
            cell.border, cell.font = borde, font_reg_9
            if idx % 2 == 0:
                cell.fill = fill_zebra

    # HOJA 5: 5_AUDITORIA_SETUPS
    estilizar_cabecera(ws_5, "AUDITORÍA ESTADÍSTICA POR ETAPA, ESTRUCTURA 1D Y RESULTADO REAL • CAZADOR TÁCTICO", f"Combina la calibración oficial del bot (Tabla 1) con el conteo dinámico en vivo sobre las {len(registros):,} señales del Registro Maestro (Tabla 2).", 8)
    ws_5.freeze_panes = "A6"
    estilizar_seccion_banner(ws_5, 4, f"1. CALIBRACIÓN ESTADÍSTICA DEL BOT (BASE AUDITADA: {len(registros):,} SEÑALES)", 7)
    estilizar_fila_headers(ws_5, 5, ["SEGMENTO / SETUP", "SEÑALES TOTALES", "REBOTES >=6%", "EFECTIVIDAD %", "MÁX SUBIDA PROM %", "DD PREVIO MEDIANO %", "STOP ÓPTIMO CALIBRADO %"])
    for idx, (seg, tot, reb, ef, sub_p, dd_p, stp) in enumerate(CALIBRACION_OFICIAL, start=1):
        fila = 5 + idx
        for c_i, val in enumerate([seg, tot, reb, ef, sub_p, dd_p, stp], start=1):
            c = ws_5.cell(fila, c_i, val)
            c.border, c.font = borde, font_reg_10
            if c_i >= 4:
                c.number_format = "0.00%"

    ws_5.row_dimensions[12].height = 10
    estilizar_seccion_banner(ws_5, 13, f"2. DISTRIBUCIÓN DINÁMICA POR RESULTADO AUDITADO (SOBRE TOTAL UNIFICADO DE {len(registros):,} SEÑALES)", 8)
    estilizar_fila_headers(ws_5, 14, ["RESULTADO REAL AUDITADO", "CANT. SEÑALES", "% DEL TOTAL", "VERDES", "AMARILLAS", "ROJAS", "SUBIDA MÁX. PROM.", "CAÍDA DD PROM."])

    lista_estados_t2 = list(ESTADOS_AUDITORIA_TABLA2)
    for est in sorted({str(r.get("resultado") or "").strip() for r in registros if str(r.get("resultado") or "").strip()}, key=_orden_clave_estado_t2):
        if est not in lista_estados_t2:
            lista_estados_t2.append(est)

    fila_tot_t2 = 15 + len(lista_estados_t2)
    for idx, estado_lbl in enumerate(lista_estados_t2):
        fila = 15 + idx
        ws_5.cell(fila, 1, estado_lbl)
        ws_5.cell(fila, 2, f"=COUNTIF('3_REGISTRO_MAESTRO'!$X$5:$X${max_ref_row},A{fila})")
        ws_5.cell(fila, 3, f"=IF($B${fila_tot_t2}=0,0,B{fila}/$B${fila_tot_t2})").number_format = "0.00%"
        ws_5.cell(fila, 4, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$X$5:$X${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\")")
        ws_5.cell(fila, 5, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$X$5:$X${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"AMARILLA\")")
        ws_5.cell(fila, 6, f"=COUNTIFS('3_REGISTRO_MAESTRO'!$X$5:$X${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"ROJA\")")
        ws_5.cell(fila, 7, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$X$5:$X${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row}),0)").number_format = "0.00%"
        ws_5.cell(fila, 8, f"=IFERROR(AVERAGEIF('3_REGISTRO_MAESTRO'!$X$5:$X${max_ref_row},A{fila},'3_REGISTRO_MAESTRO'!$P$5:$P${max_ref_row}),0)").number_format = "0.00%"
        for c_i in range(1, 9):
            cell = ws_5.cell(fila, c_i)
            cell.border, cell.font = borde, font_reg_9
            if idx % 2 == 1:
                cell.fill = fill_zebra

    ws_5.cell(fila_tot_t2, 1, "TOTAL SEÑALES AUDITADAS")
    for col_s in (2, 4, 5, 6):
        col_let = get_column_letter(col_s)
        ws_5.cell(fila_tot_t2, col_s, f"=SUM({col_let}15:{col_let}{fila_tot_t2 - 1})")
    ws_5.cell(fila_tot_t2, 3, f"=SUM(C15:C{fila_tot_t2 - 1})").number_format = "0.00%"
    ws_5.cell(fila_tot_t2, 7, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!O5:O{max_ref_row}),0)").number_format = "0.00%"
    ws_5.cell(fila_tot_t2, 8, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!P5:P{max_ref_row}),0)").number_format = "0.00%"
    for c_i in range(1, 9):
        cell = ws_5.cell(fila_tot_t2, c_i)
        cell.border, cell.fill, cell.font = borde, fill_total, font_bold_10

    # HOJA 6: 6_FILTRO_POTENCIAL_VERDE
    headers_6 = ["ETAPA DEL EMBUDO EXCLUYENTE", "SEÑALES", "% DEL UNIVERSO", "REBOTE >= +8% (REAL)", "BENCHMARK AUDITORÍA", "DESTINO OPERATIVO"]
    estilizar_cabecera(ws_6, "CAZADOR TÁCTICO • EMBUDO EXCLUYENTE 6 LEYES & GRADUACIÓN A PRE-EXPLOSIÓN (>= 90%)", "Etapa final de limpieza: solo las monedas en ROJO que superan las 6 Leyes con Probabilidad IA >= 90% pasan a color VERDE en Pre-Explosión.", len(headers_6))
    estilizar_fila_headers(ws_6, 4, headers_6)
    ws_6.freeze_panes = "A5"
    ws_6.auto_filter.ref = f"A4:{get_column_letter(len(headers_6))}4"

    embudo_defs = [
        ("1. VERDE TOTAL (Universo Bruto 100%)", f"=COUNTIF('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\")", f"=IF(B5=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B5)", 0.432, "Universo bruto detectado en Verde (Base 100%)"),
        ("2. PASO 1 • DESCARTADA_MALEZA (Caída / Falso Verde)", f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"DESCARTADA_MALEZA\")", f"=IF(B6=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"DESCARTADA_MALEZA\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B6)", 0.065, "Bloqueada de raíz por Filtro Ley 1 (Vigilancia 30d)"),
        ("3. PASO 2 • RETENER (Sin Escalada ni Confluencia)", f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"NO\")", f"=IF(B7=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"NO\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B7)", 0.206, "En espera de recurrencia o confirmación (30d)"),
        ("4. PASO 3 • CONFLUENCIA PRE-EXP (En Maduración / Rep<3)", f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"SÍ*\")", f"=IF(B8=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"SÍ*\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B8)", 0.655, "Detectada en ambos radares; aguarda escalada >=90%"),
        ("5. PASO 4 • ESCALADA EN CURSO (🟢->🟡 o Rep<3)", f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"<>NO (SOLO VERDE)\")", f"=IF(B9=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"<>NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B9)", 0.672, "Momentum iniciado; falta completar Rojo >=90%"),
        ("6. PASO 5 • GRADUADA A PRE-EXPLOSIÓN VERDE (Prob >= 90%)", f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"APROBADA_A_PRE_EXPLOSION\")", f"=IF(B10=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"APROBADA_A_PRE_EXPLOSION\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B10)", 0.698, "Filtro Elite Final (>=90%): Pasa a Verde Pre-Explosión"),
    ]
    for idx, (etp_lbl, f_cnt, f_reb, bench, dest) in enumerate(embudo_defs, start=1):
        fila = 4 + idx
        ws_6.cell(fila, 1, etp_lbl)
        ws_6.cell(fila, 2, f_cnt)
        ws_6.cell(fila, 3, f"=IF(B5=0,0,B{fila}/B5)").number_format = "0.00%"
        ws_6.cell(fila, 4, f_reb).number_format = "0.00%"
        ws_6.cell(fila, 5, bench).number_format = "0.00%"
        ws_6.cell(fila, 6, dest)
        for c_i in range(1, 7):
            ws_6.cell(fila, c_i).border = borde
            ws_6.cell(fila, c_i).font = font_reg_10

    ws_6.cell(11, 1, "TOTAL CONTROL EMBUDO EXCLUYENTE (Pasos 2 a 6)")
    ws_6.cell(11, 2, "=SUM(B6:B10)")
    ws_6.cell(11, 3, "=SUM(C6:C10)").number_format = "0.00%"
    ws_6.cell(11, 4, "=D5").number_format = "0.00%"
    ws_6.cell(11, 5, 0.432).number_format = "0.00%"
    ws_6.cell(11, 6, "100% del Universo Verde Auditado Sin Fugas")
    for c_i in range(1, 7):
        cell = ws_6.cell(11, c_i)
        cell.border, cell.fill, cell.font = borde, fill_total, font_bold_10

    # HOJA 7: 7_SEGUIMIENTO_GRADUADAS_30D
    headers_7 = ["N°", "MONEDA", "FECHA 1ª DETEC.", "PRECIO DETEC. ($)", "FECHA GRADUACIÓN (>=90%)", "PRECIO GRADUACIÓN ($)", "PROB. IA GRAD.", "ESCALADA PREVIA", "¿PASÓ A PRE-EXP VERDE?", "PRECIO MÁX. ALCANZADO ($)", "MÁX. SUBIDA DESDE DETEC. %", "TIEMPO AL PICO (h)", "TIEMPO AL PICO (días)", "ESTADO SEGUIMIENTO 30D"]
    estilizar_cabecera(ws_7, "ETAPA 1 • SEGUIMIENTO OBLIGATORIO 30 DÍAS DE MONEDAS GRADUADAS A PRE-EXPLOSIÓN (>= 90%)", "Monedas que completaron limpieza en ROJO (>= 90%) y pasaron a VERDE en Etapa 2 (Pre-Explosión). Se evalúa su evolución real durante 30 días.", len(headers_7))
    estilizar_fila_headers(ws_7, 4, headers_7)
    ws_7.freeze_panes = "A5"
    ws_7.auto_filter.ref = f"A4:{get_column_letter(len(headers_7))}4"

    for idx, g in enumerate(graduadas_list, start=1):
        fila = 4 + idx
        p_det = _a_float(g.get("precio_inicio"), 0.0)
        p_grad = _a_float(g.get("precio_graduacion"), p_det)
        p_max = max(_a_float(g.get("precio_max"), p_grad), p_grad, p_det)
        t_h = _a_float(g.get("tiempo_pico_h"), 0.0)
        t_d = _a_float(g.get("tiempo_pico_d"), round(t_h / 24.0, 2) if t_h > 0 else 0.0)
        dias_r = int(_a_float(g.get("dias_radar"), 0))
        estado_30 = g.get("estado_30d") or ("✅ CICLO 30D COMPLETADO" if dias_r >= DIAS_SEGUIMIENTO_OBLIGATORIO else f"⏳ EN SEGUIMIENTO 30D (Día {dias_r}/30)")
        vals = [f"=IF(B{fila}=\"\",\"\",ROW()-4)", g.get("moneda", ""), g.get("fecha_inicio", ""), p_det, g.get("fecha_graduacion", g.get("fecha_inicio", "")), p_grad, round(_a_float(g.get("prob_ia"), 91.0) / 100.0, 3), g.get("escalada", "PARCIAL (🔴)"), g.get("paso_pre_exp", "SÍ (Verde Etapa 2)"), p_max, f"=IF(D{fila}>0,(J{fila}-D{fila})/D{fila},0)", t_h, t_d, estado_30]
        for c_i, v in enumerate(vals, start=1):
            c = ws_7.cell(fila, c_i, v)
            c.border, c.font = borde, font_reg_9
            if idx % 2 == 0:
                c.fill = fill_zebra
            if c_i in (4, 6, 10):
                c.number_format = "0.000000"
            elif c_i in (7, 11):
                c.number_format = "0.00%"
            elif c_i in (12, 13):
                c.number_format = "0.0"

    fila_tot_7, fila_fin_7 = max(5 + len(graduadas_list), 6), max(4 + len(graduadas_list), 5)
    ws_7.cell(fila_tot_7, 1, "TOTAL")
    ws_7.cell(fila_tot_7, 2, f"=COUNTA(B5:B{fila_fin_7})")
    ws_7.cell(fila_tot_7, 7, f"=IFERROR(AVERAGE(G5:G{fila_fin_7}),0)").number_format = "0.00%"
    ws_7.cell(fila_tot_7, 11, f"=IFERROR(AVERAGE(K5:K{fila_fin_7}),0)").number_format = "0.00%"
    ws_7.cell(fila_tot_7, 12, f"=IFERROR(AVERAGE(L5:L{fila_fin_7}),0)").number_format = "0.0"
    ws_7.cell(fila_tot_7, 13, f"=IFERROR(AVERAGE(M5:M{fila_fin_7}),0)").number_format = "0.0"
    for c_i in range(1, 15):
        cell = ws_7.cell(fila_tot_7, c_i)
        cell.border, cell.fill, cell.font = borde, fill_total, font_bold_10

    for ws in wb.worksheets:
        col_widths = defaultdict(lambda: 10)
        for row in ws.iter_rows(min_row=4, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                v_str = "123,456.78%" if str(cell.value or "").startswith("=") else str(cell.value or "")
                if len(v_str) > col_widths[cell.column]:
                    col_widths[cell.column] = len(v_str)
        for c_idx, max_len in col_widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 12), 44)

    tmp_xlsx = f"{ruta_xlsx}.tmp.xlsx"
    wb.save(tmp_xlsx)
    os.replace(tmp_xlsx, ruta_xlsx)
    inyectar_cache_formulas_xlsx(ruta_xlsx, wb=wb)


# ==============================================================================
# GRÁFICO Y TELEGRAM (TÓPICO 4)
# ==============================================================================
def generar_grafico_resumen(ruta_png: str, registros: list, graduadas_list: list, ahora_str: str):
    try:
        por_mes = defaultdict(lambda: {"VERDE": 0, "AMARILLA": 0, "ROJA": 0})
        for r in registros:
            per, cat = str(r.get("periodo") or "")[:7], str(r.get("catalogacion") or "VERDE").upper()
            if per and cat in ("VERDE", "AMARILLA", "ROJA"):
                por_mes[per][cat] += 1
        meses = sorted(por_mes.keys())[-6:]
        if not meses:
            return None
        verdes, amarillas, rojas = [por_mes[m]["VERDE"] for m in meses], [por_mes[m]["AMARILLA"] for m in meses], [por_mes[m]["ROJA"] for m in meses]
        fig, ax = plt.subplots(figsize=(9, 4.5), dpi=130)
        x = range(len(meses))
        ax.bar(x, verdes, label="VERDE", color="#22C55E")
        ax.bar(x, amarillas, bottom=verdes, label="AMARILLA", color="#EAB308")
        ax.bar(x, rojas, bottom=[verdes[i] + amarillas[i] for i in range(len(meses))], label="ROJA", color="#EF4444")
        ax.set_xticks(list(x))
        ax.set_xticklabels(meses, fontsize=9)
        ax.set_ylabel("Señales Auditadas")
        ax.set_title(f"Cazador Táctico {VERSION_BOT} • Evolución Mensual ({len(registros):,} señales | {len(graduadas_list)} graduadas >=90%)\n{ahora_str} ART", fontsize=10, fontweight="bold")
        ax.legend(loc="upper left")
        ax.grid(axis="y", linestyle="--", alpha=0.4)
        plt.tight_layout()
        plt.savefig(ruta_png)
        plt.close(fig)
        return ruta_png
    except Exception:
        return None


def enviar_telegram_mensaje(texto: str):
    if not (TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID):
        return
    payload = {"chat_id": TELEGRAM_CHAT_ID, "text": texto, "parse_mode": "HTML", "disable_web_page_preview": True}
    if TOPIC_ID_TACTICO and TOPIC_ID_TACTICO.isdigit() and int(TOPIC_ID_TACTICO) > 0:
        payload["message_thread_id"] = int(TOPIC_ID_TACTICO)
    try:
        HTTP_SESSION.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage", json=payload, timeout=10)
    except Exception:
        pass


def enviar_telegram_documento(ruta_archivo: str, caption: str = ""):
    if not (TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID and os.path.exists(ruta_archivo)):
        return
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000], "parse_mode": "HTML"}
    if TOPIC_ID_TACTICO and TOPIC_ID_TACTICO.isdigit() and int(TOPIC_ID_TACTICO) > 0:
        data["message_thread_id"] = int(TOPIC_ID_TACTICO)
    try:
        with open(ruta_archivo, "rb") as f:
            HTTP_SESSION.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument", data=data, files={"document": f}, timeout=20)
    except Exception:
        pass


def enviar_telegram_foto(ruta_foto: str, caption: str = ""):
    if not (TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID and os.path.exists(ruta_foto)):
        return
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000], "parse_mode": "HTML"}
    if TOPIC_ID_TACTICO and TOPIC_ID_TACTICO.isdigit() and int(TOPIC_ID_TACTICO) > 0:
        data["message_thread_id"] = int(TOPIC_ID_TACTICO)
    try:
        with open(ruta_foto, "rb") as f:
            HTTP_SESSION.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto", data=data, files={"photo": f}, timeout=15)
    except Exception:
        pass


def limpiar_archivos_excel_heredados():
    for ruta_old in ARCHIVOS_EXCEL_HEREDADOS:
        if os.path.exists(ruta_old):
            try:
                os.remove(ruta_old)
            except Exception:
                pass


# ==============================================================================
# PIPELINE PRINCIPAL V7.8.1
# ==============================================================================
def main():
    t_inicio = time.time()
    hoy_dt = ahora_art()
    fecha_hoy, hora_hoy, ahora_str, periodo_actual = hoy_dt.strftime("%Y-%m-%d"), hoy_dt.strftime("%H:%M"), hoy_dt.strftime("%Y-%m-%d %H:%M"), hoy_dt.strftime("%Y-%m")
    log(f"Iniciando Cazador Táctico {VERSION_BOT}...")

    tickers_24hr = binance_get("/api/v3/ticker/24hr", timeout=6)
    btc_ctx = obtener_contexto_btc(tickers_24hr)
    precios_vivos = obtener_mapa_precios_spot(tickers_24hr)
    log(f"1/6 Binance conectado (BTC: {btc_ctx} | {len(precios_vivos)} pares activos)")

    historial_perlas = cargar_y_blindar_historial_perlas(fecha_hoy)
    activas, graduadas = historial_perlas["activas"], historial_perlas["graduadas"]

    for mon, f_xl in importar_graduadas_desde_excel_unico(fecha_hoy).items():
        if mon not in graduadas:
            graduadas[mon] = f_xl
            activas.pop(mon, None)

    if not activas:
        for mon, f_xl in importar_activas_desde_excel_unico(fecha_hoy).items():
            if mon not in graduadas:
                activas[mon] = f_xl

    ganadoras_raw = cargar_json(ARCHIVO_HISTORIAL_GANADORAS, {"ganadoras": []})
    todos_registros = deduplicar_registros(cargar_registros_maestros(historial_perlas, ganadoras_raw, fecha_hoy))
    log(f"2/6 Historial cargado ({len(todos_registros):,} registros | {len(graduadas)} graduadas | {len(activas)} activas)")

    stats_por_moneda = defaultdict(lambda: {"rep": 0, "wins": 0})
    for r in todos_registros:
        stats_por_moneda[r["moneda"]]["rep"] += 1
        if _a_float(r.get("max_subida"), 0.0) >= UMBRAL_REBOTE_PCT:
            stats_por_moneda[r["moneda"]]["wins"] += 1

    universo = escanear_universo_3_bandas(tickers_24hr)
    mtf_map = analizar_universo_paralelo(universo, max_workers=16)
    log(f"3/6 Escaneo 3 Bandas + Multi-TF completado ({len(mtf_map)}/{len(universo)} monedas analizadas)")

    nuevas_graduadas = []
    for cand in universo:
        mon = cand["moneda"]
        mtf = mtf_map.get(mon)
        if not mtf:
            continue
        ev = evaluar_probabilidad_y_etapa(cand, mtf, stats_por_moneda[mon])
        p_act = _a_float(cand["precio"], 0.0)
        cat, prob_ia, grad = ev["catalogacion"], ev["prob_ia"], ev["graduada"]

        todos_registros.append(_construir_registro_base(
            fecha=fecha_hoy, hora=hora_hoy, moneda=mon, catalogacion=cat, etapa_blindaje=ev["etapa_blindaje"],
            precio_ini=p_act, var_24h=round(_a_float(cand["chg_24h"], 0.0) / 100.0, 4),
            vol_1h=mtf["vol_ratio_1h"], taker_buy=mtf["taker_buy_pct"], btc_ctx=btc_ctx, precio_max=p_act,
            orden_mov=mtf["gatillo_15m"], estructura_1d=mtf["estructura_1d"], fib=mtf["fib_30d"], rsi_1h=mtf["rsi_1h"],
            resultado="EN_SEGUIMIENTO_30D (Día 0/30)", paso_pre_exp="SÍ (Pre-Exp)" if grad else "NO",
            origen=f"Cazador {VERSION_BOT}", entrega_pre_exp="APROBADA_A_PRE_EXPLOSION" if grad else "RETENER_EN_CAZADOR",
            confluencia="SÍ (65.5%)" if grad else "NO", motivo_6_leyes=ev["motivo"], ventana_subida=ev["ventana_corta"],
        ))

        if mon in graduadas:
            g = graduadas[mon]
            g["precio_actual"], g["precio_max"] = p_act, max(_a_float(g.get("precio_max"), p_act), p_act)
            g.update({k: mtf[k] for k in ("estructura_1d", "fib_30d", "compresion_4h", "rsi_1h", "vol_ratio_1h", "ob_ratio")})
            g["prob_ia"] = calcular_probabilidad_real_ficha(g, stats_por_moneda[mon])
        else:
            prev = activas.get(mon, {})
            p_ini = _a_float(prev.get("precio_inicio"), p_act) if _a_float(prev.get("precio_inicio"), 0.0) > 0 else p_act
            ficha = _normalizar_ficha(mon, {
                "moneda": mon, "fecha_inicio": prev.get("fecha_inicio") or fecha_hoy,
                "fecha_graduacion": fecha_hoy if grad else "", "precio_inicio": p_ini,
                "precio_graduacion": p_act if grad else p_ini, "precio_actual": p_act,
                "precio_max": max(_a_float(prev.get("precio_max"), p_act), p_act, p_ini),
                "prob_ia": prob_ia, "catalogacion": cat, "etapa_blindaje": ev["etapa_blindaje"],
                "estructura_1d": mtf["estructura_1d"], "fib_30d": mtf["fib_30d"],
                "compresion_4h": mtf["compresion_4h"], "rsi_1h": mtf["rsi_1h"],
                "vol_ratio_1h": mtf["vol_ratio_1h"], "ob_ratio": mtf["ob_ratio"],
                "ventana": ev["ventana"], "graduada": grad, "motivo": ev["motivo"],
            }, fecha_hoy)
            if grad:
                ficha["prob_ia"] = calcular_probabilidad_real_ficha(ficha, stats_por_moneda[mon])
                graduadas[mon] = ficha
                activas.pop(mon, None)
                nuevas_graduadas.append(ficha)
            else:
                activas[mon] = ficha

    monedas_auditar = list(graduadas.keys()) + list(activas.keys()) + [r["moneda"] for r in todos_registros[-60:]]
    velas_1d_map = auditar_velas_historicas_monedas(monedas_auditar, max_workers=16)
    todos_registros = enriquecer_6_leyes_y_auditar(deduplicar_registros(todos_registros), precios_vivos, hoy_dt, velas_1d_map)
    auditar_retornos_24h_48h_binance(todos_registros, hoy_dt, max_monedas=30)

    hidratar_fichas_desde_registros_maestros(activas, graduadas, todos_registros, precios_vivos, hoy_dt, velas_1d_map)
    actualizar_fichas_seguimiento_global(activas, graduadas, precios_vivos, hoy_dt)
    log("4/6 Auditoría 6 Leyes e hidratación MTF completadas")

    graduadas_list = sorted(graduadas.values(), key=lambda x: (-_a_float(x.get("prob_ia"), 90.0), str(x.get("fecha_graduacion") or ""), x.get("moneda", "")))
    activas_list = sorted(activas.values(), key=lambda x: (-_a_float(x.get("prob_ia"), 50.0), x.get("moneda", "")))

    historial_perlas.update({"ultima_actualizacion": ahora_str, "activas": activas, "graduadas": graduadas})
    guardar_json(ARCHIVO_HISTORIAL_PERLAS, historial_perlas)
    guardar_json(ARCHIVO_HISTORIAL_GANADORAS, consolidar_ganadoras_unificadas(ganadoras_raw, todos_registros))

    construir_workbook_7_hojas(ARCHIVO_EXCEL_UNICO, todos_registros, activas_list, graduadas_list, precios_vivos, btc_ctx, ahora_str, periodo_actual, mtf_cache=mtf_map)
    limpiar_archivos_excel_heredados()

    guardar_json(ARCHIVO_REPORTE_JSON, {
        "version": VERSION_BOT, "actualizado_art": ahora_str, "btc_contexto": btc_ctx,
        "total_registros_maestro": len(todos_registros), "activas_radar_30d": len(activas_list),
        "graduadas_pre_explosion": len(graduadas_list), "top_graduadas": graduadas_list[:15], "top_radar": activas_list[:20],
    })
    log("5/6 Excel de 7 hojas y reportes JSON generados")

    lineas = [
        f"🎯 <b>CAZADOR TÁCTICO {VERSION_BOT}</b> • <code>{ahora_str} ART</code>",
        f"📊 <b>BTC:</b> {btc_ctx} | <b>Base Auditada:</b> {len(todos_registros):,} señales",
        f"🛡️ <b>Graduadas Pre-Explosión (>=90%):</b> {len(graduadas_list)} | <b>Radar Activo 30D:</b> {len(activas_list)}",
    ]
    if nuevas_graduadas:
        lineas.append("\n🚨 <b>NUEVAS GRADUADAS A PRE-EXPLOSIÓN VERDE:</b>")
        for g in nuevas_graduadas[:5]:
            lineas.append(f"• <b>{g['moneda']}</b> | Prob: <b>{g['prob_ia']:.1f}%</b> | Precio: <code>${g['precio_actual']:.6f}</code> | {g['motivo']}")
    elif graduadas_list:
        lineas.append("\n🏆 <b>TOP GRADUADAS VIGENTES (>=90%):</b>")
        for g in graduadas_list[:5]:
            lineas.append(f"• <b>{g['moneda']}</b> | Blindaje: <b>{g['prob_ia']:.1f}%</b> | Avance: <b>{_a_float(g.get('avance_seq'), 0.0) * 100.0:+.2f}%</b> | Día {g.get('dias_radar', 0)}/30")

    enviar_telegram_mensaje("\n".join(lineas))
    ruta_png = generar_grafico_resumen("resumen_cazador_tactico.png", todos_registros, graduadas_list, ahora_str)
    if ruta_png:
        enviar_telegram_foto(ruta_png, f"📈 Evolución Mensual & Auditoría 30D • Cazador Táctico {VERSION_BOT}")
    enviar_telegram_documento(ARCHIVO_EXCEL_UNICO, f"📘 <b>{ARCHIVO_EXCEL_UNICO}</b> ({VERSION_BOT} • 7 Hojas Auditadas • {len(todos_registros):,} señales)")
    log(f"6/6 Ejecución {VERSION_BOT} finalizada con éxito en {time.time() - t_inicio:.1f}s.")


if __name__ == "__main__":
    main()
