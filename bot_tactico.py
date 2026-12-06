#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ETAPA 1 • CAZADOR TÁCTICO V7.8.0 UNIFICADO (LIBRO ÚNICO DEFINITIVO DE 7 HOJAS)
==============================================================================
Mejoras estructurales, matemáticas y de auditoría aplicadas sobre V7.7.1:
1. [AUDITORÍA INTRADIARIA REAL CON KLINES BINANCE]
     Nuevo motor `auditar_trayectoria_velas_1h()` que inspecciona las velas
     reales desde la detección (hasta 30d) para calcular con precisión exacta
     `precio_max`, `max_subida`, `max_dd`, `tiempo_pico_h`, `orden_mov`
     ("SUBIÓ PRIMERO" vs "CAYÓ PRIMERO"), `ret_24h` y `ret_48h`, evitando perder
     picos ocurridos entre ejecuciones del bot.
2. [DEDUPLICACIÓN INTELIGENTE POR (FECHA, MONEDA) CON JERARQUÍA DE COLOR]
     Evita duplicados intradía cuando una moneda escala de VERDE -> AMARILLA
     -> ROJA en la misma fecha, conservando la máxima catalogación alcanzada
     y fusionando métricas sin inflar el conteo diario/mensual.
3. [RSI DE WILDER REAL (RMA) + VALIDACIÓN DE VOLUMEN Y ORDER BOOK]
     Reemplazo del RSI simple por el algoritmo exacto de Wilder (coincidente con
     Binance/TradingView) y protección contra divisiones por cero o velas incompletas.
4. [EMBUDO 100% EXCLUYENTE Y SINCRONIZADO EN HOJA 6 (`6_FILTRO_POTENCIAL_VERDE`)]
     Partición estricta sin solapamientos ni registros huérfanos: cada señal
     VERDE pertenece a un único paso excluyente (Pasos 1 a 5), garantizando
     `SUMA(B6:B10) == B5` y `SUMA(C6:C10) == 100.00%`.
5. [EVALUADOR DE FÓRMULAS EXCEL ROBUSTO (UNARIOS, PRECEDENCIA Y TIPOS XML)]
     Soporte para números negativos unarios, división/multiplicación encadenada
     y limpieza estricta de atributos `t="str"` / numéricos en XML para máxima
     compatibilidad con Excel, Google Sheets, WPS y visores móviles.
6. [GENERACIÓN CON `google-genai` ACTUALIZADO + FALLBACK REST]
     Usa el SDK oficial `google-genai` (con fallback REST automático) y
     limpieza garantizada de archivos temporales (`resumen_tactico.png`).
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
from datetime import datetime, timezone, timedelta
from collections import defaultdict
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ==============================================================================
# CONFIGURACIÓN GLOBAL • CAZADOR TÁCTICO V7.8.0 (ARCHIVO ÚNICO DEFINITIVO)
# ==============================================================================
VERSION_BOT = "V7.8.0"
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

JERARQUIA_COLOR = {"VERDE": 1, "AMARILLA": 2, "ROJA": 3}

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

SEGMENTOS_AUDITORIA_TABLA1 = [
    ("3⭐⭐⭐ ROJO CERTIFICADO", "H", "3⭐⭐⭐ ROJO CERTIFICADO", -0.035),
    ("2⭐⭐ AMARILLO",          "H", "2⭐⭐ AMARILLO",          -0.035),
    ("1⭐ VERDE",               "H", "1⭐ VERDE",               -0.035),
    ("Compresión Base 1d",      "U", "Compresión Base 1d",      -0.035),
    ("Suelo / Base 1d",         "U", "Suelo / Base 1d",         -0.035),
    ("Recuperación 1d",         "U", "Recuperación 1d",         -0.035),
    ("Tramo Alto 1d",           "U", "Tramo Alto 1d",           -0.035),
]

ESTADOS_AUDITORIA_TABLA2 = [
    "GANADORA_OBJETIVO (>=+10%)",
    "REBOTE_EXITOSO (>=+8%)",
    "AVANCE_MODERADO (+4% a +8%)",
    "EN_CURSO_RADAR",
    "EN_MADURACION (<=3d)",
    "INVALIDADA (<-7%)",
    "LATERAL_SIN_IMPULSO",
    "HISTORICO_TELEGRAM",
]

MESES_ES = {
    "01": "Enero", "02": "Febrero", "03": "Marzo", "04": "Abril",
    "05": "Mayo", "06": "Junio", "07": "Julio", "08": "Agosto",
    "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre"
}


# ==============================================================================
# SESIÓN HTTP CON POOL Y REINTENTOS INTELIGENTES
# ==============================================================================
def _crear_sesion_http() -> requests.Session:
    s = requests.Session()
    retry = Retry(
        total=3,
        backoff_factor=0.4,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "POST"],
    )
    adapter = HTTPAdapter(pool_connections=25, pool_maxsize=25, max_retries=retry)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({"User-Agent": f"CazadorTactico/{VERSION_BOT}"})
    return s


HTTP_SESSION = _crear_sesion_http()


# ==============================================================================
# UTILIDADES DE TIEMPO, RED, NORMALIZACIÓN Y PUREZA SPOT
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def _a_float(val, default=0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    try:
        if isinstance(val, str):
            val = val.replace("%", "").replace("$", "").replace(",", ".").strip()
            if not val:
                return float(default)
        num = float(val)
        if math.isnan(num) or math.isinf(num):
            return float(default)
        return num
    except Exception:
        return float(default)


def _formatear_nombre_mes(periodo: str) -> str:
    per = str(periodo or "")[:7]
    if "-" in per:
        anio, mes_cod = per.split("-", 1)
        mes_nom = MESES_ES.get(mes_cod.zfill(2), mes_cod)
        return f"{mes_nom} {anio}"
    return per


def es_moneda_valida_en_vivo(base_asset: str, precio: float) -> bool:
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


def es_moneda_historica_valida(base_asset: str) -> bool:
    base = (base_asset or "").upper().strip()
    if not base or base in STABLECOINS_EXCLUIDAS or base in SINTETICOS_EXCLUIDAS:
        return False
    if any(base.endswith(suf) and len(base) > len(suf) + 1 for suf in SUFIJOS_APALANCADOS):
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
            r = HTTP_SESSION.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
            if r.status_code in (418, 429):
                time.sleep(0.9)
        except Exception:
            continue
    return None


def obtener_precio_historico_binance_1d(moneda: str, fecha_str: str) -> float:
    """Rescata el precio de apertura/cierre diario de Binance para una fecha YYYY-MM-DD."""
    try:
        dt = datetime.strptime(str(fecha_str)[:10], "%Y-%m-%d").replace(tzinfo=timezone.utc)
        start_ms = int(dt.timestamp() * 1000)
        end_ms = start_ms + 86400 * 1000
        klines = binance_get(
            "/api/v3/klines",
            {"symbol": f"{moneda}USDT", "interval": "1d", "startTime": start_ms, "endTime": end_ms, "limit": 1},
            timeout=6,
        )
        if isinstance(klines, list) and klines:
            p_open = _a_float(klines[0][1], 0.0)
            p_close = _a_float(klines[0][4], 0.0)
            return p_open if p_open > 0 else p_close
    except Exception:
        pass
    return 0.0


def auditar_trayectoria_velas_1h(moneda: str, dt_inicio_art: datetime, p_ini: float, ahora_dt: datetime):
    """
    [NUEVO V7.8.0] Descarga velas 1h desde la detección (hasta 30 días) para
    calcular el máximo real, drawdown real, tiempo exacto al pico, orden de
    movimiento (subió primero vs cayó primero) y retornos exactos a 24h y 48h.
    """
    if p_ini <= 0:
        return None
    try:
        start_utc = dt_inicio_art.astimezone(timezone.utc)
        fin_ventana_utc = min(ahora_dt.astimezone(timezone.utc), start_utc + timedelta(days=DIAS_SEGUIMIENTO_OBLIGATORIO))
        start_ms = int(start_utc.timestamp() * 1000)
        end_ms = int(fin_ventana_utc.timestamp() * 1000)
        if end_ms <= start_ms + 3600 * 1000:
            return None

        klines = binance_get(
            "/api/v3/klines",
            {"symbol": f"{moneda}USDT", "interval": "1h", "startTime": start_ms, "endTime": end_ms, "limit": 720},
            timeout=8,
        )
        if not isinstance(klines, list) or not klines:
            return None

        p_max = p_ini
        p_min = p_ini
        hora_pico = 0.0
        primer_hit_subida_idx = None
        primer_hit_stop_idx = None
        ret_24h = None
        ret_48h = None

        for idx, k in enumerate(klines):
            open_time_ms = int(k[0])
            high_v = _a_float(k[2], p_ini)
            low_v = _a_float(k[3], p_ini)
            close_v = _a_float(k[4], p_ini)
            horas_trans = max((open_time_ms - start_ms) / 3600000.0, 0.0)

            if high_v > p_max:
                p_max = high_v
                hora_pico = round(horas_trans + 0.5, 1)
            if low_v < p_min:
                p_min = low_v

            sub_vela = (high_v - p_ini) / p_ini
            dd_vela = (low_v - p_ini) / p_ini

            if primer_hit_subida_idx is None and sub_vela >= 0.04:
                primer_hit_subida_idx = idx
            if primer_hit_stop_idx is None and dd_vela <= STOP_OPTIMO_CALIBRADO:
                primer_hit_stop_idx = idx

            if ret_24h is None and horas_trans >= 23.5:
                ret_24h = round((close_v - p_ini) / p_ini, 6)
            if ret_48h is None and horas_trans >= 47.5:
                ret_48h = round((close_v - p_ini) / p_ini, 6)

        max_subida = round((p_max - p_ini) / p_ini, 6)
        max_dd = round((p_min - p_ini) / p_ini, 6)

        if primer_hit_subida_idx is not None and (primer_hit_stop_idx is None or primer_hit_subida_idx <= primer_hit_stop_idx):
            orden_mov = "SUBIÓ PRIMERO"
        elif primer_hit_stop_idx is not None and (primer_hit_subida_idx is None or primer_hit_stop_idx < primer_hit_subida_idx):
            orden_mov = "CAYÓ PRIMERO"
        else:
            orden_mov = "LATERAL"

        return {
            "precio_max": p_max,
            "max_subida": max_subida,
            "max_dd": max_dd,
            "tiempo_pico_h": hora_pico,
            "orden_mov": orden_mov,
            "ret_24h": ret_24h,
            "ret_48h": ret_48h,
        }
    except Exception:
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
    tmp_ruta = f"{ruta}.tmp"
    with open(tmp_ruta, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp_ruta, ruta)


def _normalizar_catalogacion(exp: dict) -> str:
    """Devuelve ROJA / AMARILLA / VERDE (para 3_REGISTRO_MAESTRO)."""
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


def _etapa_radar_masculina(cat: str) -> str:
    """Devuelve ROJO / AMARILLO / VERDE (para 2_RADAR_ACTIVO_IA)."""
    c = str(cat or "VERDE").upper().strip()
    if "ROJ" in c:
        return "ROJO"
    if "AMARILL" in c:
        return "AMARILLO"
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

    if graduada:
        cat = "ROJA"
        prob = max(prob, UMBRAL_PROB_GRADUACION)

    etapa_blindaje = exp.get("etapa_blindaje") or (
        "3⭐⭐⭐ ROJO CERTIFICADO" if cat == "ROJA"
        else ("2⭐⭐ AMARILLO" if cat == "AMARILLA" else "1⭐ VERDE")
    )
    if graduada:
        etapa_blindaje = "3⭐⭐⭐ ROJO CERTIFICADO"

    accion_default = (
        "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO"
        if graduada
        else (
            "SEGUIMIENTO_SEMANAL | ROJO_FILTRO_90" if cat == "ROJA"
            else ("SEGUIMIENTO_SEMANAL | AMARILLO_MADURACION" if cat == "AMARILLA" else "SEGUIMIENTO_SEMANAL | VERDE_SIEMBRA")
        )
    )
    dictamen_default = (
        f"🛡️ Graduada a Pre-Explosión Verde ({etapa_blindaje} • Prob {prob:.1f}% >= 90% • Día {dias_radar}/30)"
        if graduada
        else f"⏳ {_etapa_radar_masculina(cat).title()} en Limpieza ({etapa_blindaje} • Prob {prob:.1f}% < 90% • Día {dias_radar}/30)"
    )

    exp["moneda"] = mon
    exp["fecha_inicio"] = str(exp.get("fecha_inicio") or exp.get("fecha_det") or fecha_default)[:10]
    exp["fecha_graduacion"] = str(exp.get("fecha_graduacion") or (exp["fecha_inicio"] if graduada else ""))[:10]
    exp["precio_inicio"] = p_ini
    exp["precio_graduacion"] = _a_float(exp.get("precio_graduacion"), default=p_ini)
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
    exp["motivo"] = str(exp.get("motivo") or "Seguimiento multi-TF")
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
                norm = _normalizar_ficha(str(k), v, fecha_default)
                if norm["moneda"] and es_moneda_historica_valida(norm["moneda"]):
                    if norm.get("graduada"):
                        graduadas_out[norm["moneda"]] = norm
                    else:
                        activas_out[norm["moneda"]] = norm
        elif isinstance(act_src, list):
            for idx, v in enumerate(act_src):
                norm = _normalizar_ficha(f"COIN_{idx}", v, fecha_default)
                if norm["moneda"] and es_moneda_historica_valida(norm["moneda"]):
                    if norm.get("graduada"):
                        graduadas_out[norm["moneda"]] = norm
                    else:
                        activas_out[norm["moneda"]] = norm

        if isinstance(grad_src, dict):
            for k, v in grad_src.items():
                v_copy = dict(v) if isinstance(v, dict) else {}
                v_copy["graduada"] = True
                norm = _normalizar_ficha(str(k), v_copy, fecha_default)
                if norm["moneda"] and es_moneda_historica_valida(norm["moneda"]):
                    graduadas_out[norm["moneda"]] = norm
                    activas_out.pop(norm["moneda"], None)
        elif isinstance(grad_src, list):
            for idx, v in enumerate(grad_src):
                v_copy = dict(v) if isinstance(v, dict) else {}
                v_copy["graduada"] = True
                norm = _normalizar_ficha(f"COIN_{idx}", v_copy, fecha_default)
                if norm["moneda"] and es_moneda_historica_valida(norm["moneda"]):
                    graduadas_out[norm["moneda"]] = norm
                    activas_out.pop(norm["moneda"], None)
    else:
        for k, v in raw.items():
            if isinstance(v, dict):
                norm = _normalizar_ficha(str(k), v, fecha_default)
                if norm["moneda"] and es_moneda_historica_valida(norm["moneda"]):
                    if norm.get("graduada"):
                        graduadas_out[norm["moneda"]] = norm
                    else:
                        activas_out[norm["moneda"]] = norm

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
            wb = openpyxl.load_workbook(ruta, data_only=True)
            if "7_SEGUIMIENTO_GRADUADAS_30D" not in wb.sheetnames:
                continue
            ws = wb["7_SEGUIMIENTO_GRADUADAS_30D"]
            for r in range(5, ws.max_row + 1):
                mon = str(ws.cell(r, 2).value or "").strip().upper()
                if not mon or not es_moneda_historica_valida(mon):
                    continue
                p_det = _a_float(ws.cell(r, 4).value, default=0.0)
                p_grad = _a_float(ws.cell(r, 6).value, default=p_det)
                prob_raw = _a_float(ws.cell(r, 7).value, default=0.91)
                prob = round(prob_raw * 100.0 if 0 < prob_raw <= 1.0 else prob_raw, 1)
                p_max = max(_a_float(ws.cell(r, 10).value, default=p_grad), p_grad, p_det)
                candidato = {
                    "moneda": mon,
                    "fecha_inicio": str(ws.cell(r, 3).value or fecha_default)[:10],
                    "fecha_graduacion": str(ws.cell(r, 5).value or fecha_default)[:10],
                    "precio_inicio": p_det,
                    "precio_graduacion": p_grad,
                    "precio_actual": p_grad if p_grad > 0 else p_max,
                    "precio_max": p_max,
                    "prob_ia": max(prob, UMBRAL_PROB_GRADUACION),
                    "catalogacion": "ROJA",
                    "etapa_blindaje": "3⭐⭐⭐ ROJO CERTIFICADO",
                    "escalada": str(ws.cell(r, 8).value or "PARCIAL (🔴)"),
                    "paso_pre_exp": str(ws.cell(r, 9).value or "SÍ (Verde Etapa 2)"),
                    "max_subida_det": _a_float(ws.cell(r, 11).value, default=0.0),
                    "tiempo_pico_h": _a_float(ws.cell(r, 12).value, default=0.0),
                    "tiempo_pico_d": _a_float(ws.cell(r, 13).value, default=0.0),
                    "estado_30d": str(ws.cell(r, 14).value or "⏳ EN SEGUIMIENTO 30D"),
                    "ventana": "0-2 días",
                    "graduada": True,
                    "accion_matriz": "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO",
                    "dictamen": f"🛡️ Graduada a Pre-Explosión Verde (3⭐⭐⭐ ROJO CERTIFICADO • Prob {max(prob, UMBRAL_PROB_GRADUACION):.1f}% >= 90%)",
                }
                if mon not in grad_map or _a_float(candidato["prob_ia"]) > _a_float(grad_map[mon]["prob_ia"]):
                    grad_map[mon] = candidato
        except Exception:
            continue
    return grad_map


def importar_activas_desde_excel_unico(fecha_default: str) -> dict:
    """Rescata las monedas activas de 2_RADAR_ACTIVO_IA si no existe historial_perlas.json."""
    act_map = {}
    for ruta in _rutas_excel_disponibles():
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True)
            if "2_RADAR_ACTIVO_IA" not in wb.sheetnames:
                continue
            ws = wb["2_RADAR_ACTIVO_IA"]
            for r in range(5, ws.max_row + 1):
                mon = str(ws.cell(r, 1).value or "").strip().upper()
                if not mon or not es_moneda_historica_valida(mon):
                    continue
                etapa_raw = str(ws.cell(r, 2).value or "AMARILLO").strip().upper()
                cat = "ROJA" if "ROJ" in etapa_raw else ("AMARILLA" if "AMARILL" in etapa_raw else "VERDE")
                prob_raw = _a_float(ws.cell(r, 3).value, default=0.5)
                prob = round(prob_raw * 100.0 if 0 < prob_raw <= 1.0 else prob_raw, 1)
                p_ini = _a_float(ws.cell(r, 4).value, default=0.0)
                p_act = _a_float(ws.cell(r, 5).value, default=p_ini)
                dictamen = str(ws.cell(r, 11).value or "")
                m_dia = re.search(r"Día\s+(\d+)/30", dictamen)
                dias_r = int(m_dia.group(1)) if m_dia else 0
                ficha = _normalizar_ficha(
                    mon,
                    {
                        "moneda": mon,
                        "catalogacion": cat,
                        "prob_ia": prob,
                        "precio_inicio": p_ini,
                        "precio_actual": p_act,
                        "precio_max": max(p_ini, p_act),
                        "dias_radar": dias_r,
                        "estructura_1d": str(ws.cell(r, 7).value or "1d"),
                        "ventana": str(ws.cell(r, 8).value or "2-4 días"),
                        "accion_matriz": str(ws.cell(r, 10).value or ""),
                        "dictamen": dictamen,
                        "graduada": prob >= UMBRAL_PROB_GRADUACION,
                    },
                    fecha_default,
                )
                if not ficha["graduada"] and mon not in act_map:
                    act_map[mon] = ficha
        except Exception:
            continue
    return act_map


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


def obtener_mapa_precios_spot(tickers_24hr=None) -> dict:
    mapa = {}
    if isinstance(tickers_24hr, list):
        for t in tickers_24hr:
            sym = str(t.get("symbol") or "")
            if sym.endswith("USDT"):
                base = sym[:-4]
                p = _a_float(t.get("lastPrice"), default=0.0)
                if p > 0 and es_moneda_historica_valida(base):
                    mapa[base] = p
    if not mapa:
        all_p = binance_get("/api/v3/ticker/price")
        if isinstance(all_p, list):
            for it in all_p:
                sym = str(it.get("symbol") or "")
                if sym.endswith("USDT"):
                    base = sym[:-4]
                    p = _a_float(it.get("price"), default=0.0)
                    if p > 0 and es_moneda_historica_valida(base):
                        mapa[base] = p
    return mapa


def escanear_universo_3_bandas(tickers_24hr=None):
    tickers = tickers_24hr if isinstance(tickers_24hr, list) else binance_get("/api/v3/ticker/24hr")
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


def calcular_rsi_wilder(cierres, periodo=14) -> float:
    """Calcula RSI exacto de Wilder (RMA suavizado), idéntico a Binance/TradingView."""
    if len(cierres) < periodo + 1:
        return 50.0
    deltas = [cierres[i] - cierres[i - 1] for i in range(1, len(cierres))]
    gains = [max(d, 0.0) for d in deltas]
    losses = [max(-d, 0.0) for d in deltas]

    avg_g = sum(gains[:periodo]) / periodo
    avg_p = sum(losses[:periodo]) / periodo

    for i in range(periodo, len(gains)):
        avg_g = (avg_g * (periodo - 1) + gains[i]) / periodo
        avg_p = (avg_p * (periodo - 1) + losses[i]) / periodo

    if avg_p == 0:
        return 100.0
    rs = avg_g / avg_p
    return round(100.0 - (100.0 / (1.0 + rs)), 1)


def analizar_multi_tf(symbol: str, precio_actual: float):
    k1d = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "1d", "limit": 30})
    k4h = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "4h", "limit": 42})
    k1h = binance_get("/api/v3/klines", {"symbol": symbol, "interval": "1h", "limit": 60})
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
    rsi_1h = calcular_rsi_wilder(cierres_1h, 14)

    cierres_15m = [float(x[4]) for x in k15m]
    highs_15m = [float(x[2]) for x in k15m[:-4]]
    vols_15m = [float(x[7]) for x in k15m]
    vol_15m_ratio = round(
        (sum(vols_15m[-3:]) / 3.0) / max(sum(vols_15m[:-3]) / max(len(vols_15m[:-3]), 1), 1e-9),
        2,
    )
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


def analizar_universo_paralelo(universo: list, max_workers: int = 8) -> dict:
    resultados = {}
    if not universo:
        return resultados

    def _tarea(cand):
        return cand["moneda"], analizar_multi_tf(cand["symbol"], _a_float(cand["precio"]))

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futuros = [executor.submit(_tarea, c) for c in universo]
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
# CARGA UNIFICADA Y AUDITORÍA SIN PÉRDIDA DE HISTORIAL
# ==============================================================================
def _construir_registro_base(
    fecha: str,
    moneda: str,
    catalogacion: str = "VERDE",
    etapa_blindaje: str = "1⭐ VERDE",
    precio_ini: float = 0.0,
    var_24h: float = 0.0,
    vol_1h=1.0,
    taker_buy=50.0,
    btc_ctx: str = "LATERAL",
    precio_max: float = 0.0,
    max_subida: float = 0.0,
    max_dd: float = 0.0,
    tiempo_pico_h: float = 0.0,
    orden_mov: str = "LATERAL",
    ret_24h=None,
    ret_48h=None,
    estructura_1d: str = "1d",
    fib=0.5,
    rsi_1h: float = 50.0,
    resultado: str = "EN_SEGUIMIENTO_30D",
    paso_pre_exp: str = "NO",
    operada: str = "NO",
    origen: str = f"Cazador {VERSION_BOT}",
    filtro_caida: str = "OK",
    filtro_falso_verde: str = "NO_FALSO_VERDE",
    recurrencia: int = 1,
    rec_ley1: str = "NO (<3)",
    escalada: str = "NO (SOLO VERDE)",
    clasif_verde: str = "POTENCIAL_SUBIDA (MEDIO)",
    entrega_pre_exp: str = "RETENER_EN_CAZADOR",
    confluencia: str = "NO",
    motivo_6_leyes: str = "",
    ventana_subida: str = "2-4 días",
    periodo: str = "",
    nombre_mes: str = "",
    hora: str = "00:00",
):
    f_limpia = str(fecha or "")[:10]
    per = str(periodo or f_limpia[:7] or "2026-12")[:7]
    mes_codigo = per.split("-")[1] if "-" in per and len(per.split("-")) > 1 else "12"
    nom_mes = str(nombre_mes or f"{per} • {MESES_ES.get(mes_codigo, 'Diciembre')}")
    p_ini_f = _a_float(precio_ini, 0.0)
    p_max_f = max(_a_float(precio_max, p_ini_f), p_ini_f)
    sub_calc = ((p_max_f - p_ini_f) / p_ini_f) if p_ini_f > 0 else 0.0
    max_sub_f = max(_a_float(max_subida, 0.0), sub_calc)
    return {
        "fecha": f_limpia,
        "periodo": per,
        "nombre_mes": nom_mes,
        "hora": str(hora or "00:00")[:5],
        "moneda": str(moneda or "").strip().upper(),
        "catalogacion": str(catalogacion or "VERDE").upper().strip(),
        "etapa_blindaje": str(etapa_blindaje or "1⭐ VERDE"),
        "precio_ini": p_ini_f,
        "var_24h": _a_float(var_24h, 0.0),
        "vol_1h": _a_float(vol_1h, 1.0),
        "taker_buy": _a_float(taker_buy, 50.0),
        "btc_ctx": str(btc_ctx or "LATERAL"),
        "precio_max": p_max_f,
        "max_subida": round(max_sub_f, 6),
        "max_dd": _a_float(max_dd, 0.0),
        "tiempo_pico_h": _a_float(tiempo_pico_h, 0.0),
        "orden_mov": str(orden_mov or "LATERAL"),
        "ret_24h": None if ret_24h in (None, "", "-") else _a_float(ret_24h, 0.0),
        "ret_48h": None if ret_48h in (None, "", "-") else _a_float(ret_48h, 0.0),
        "estructura_1d": str(estructura_1d or "1d"),
        "fib": _a_float(fib, 0.5),
        "rsi_1h": _a_float(rsi_1h, 50.0),
        "resultado": str(resultado or "EN_SEGUIMIENTO_30D"),
        "paso_pre_exp": str(paso_pre_exp or "NO"),
        "operada": str(operada or "NO"),
        "origen": str(origen or f"Cazador {VERSION_BOT}"),
        "filtro_caida": str(filtro_caida or "OK"),
        "filtro_falso_verde": str(filtro_falso_verde or "NO_FALSO_VERDE"),
        "recurrencia": max(int(_a_float(recurrencia, 1)), 1),
        "rec_ley1": str(rec_ley1 or "NO (<3)"),
        "escalada": str(escalada or "NO (SOLO VERDE)"),
        "clasif_verde": str(clasif_verde or "POTENCIAL_SUBIDA (MEDIO)"),
        "entrega_pre_exp": str(entrega_pre_exp or "RETENER_EN_CAZADOR"),
        "confluencia": str(confluencia or "NO"),
        "motivo_6_leyes": str(motivo_6_leyes or ""),
        "ventana_subida": str(ventana_subida or "2-4 días"),
    }


def cargar_registros_maestros(historial_perlas: dict = None, ganadoras_raw=None, fecha_default: str = ""):
    registros = []

    for ruta in _rutas_excel_disponibles():
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True)
            if "3_REGISTRO_MAESTRO" not in wb.sheetnames:
                continue
            ws = wb["3_REGISTRO_MAESTRO"]
            for r in range(5, ws.max_row + 1):
                moneda = str(ws.cell(r, 6).value or "").strip().upper()
                fecha = str(ws.cell(r, 2).value or "").strip()[:10]
                if not moneda or not fecha or not es_moneda_historica_valida(moneda):
                    continue
                precio_ini = _a_float(ws.cell(r, 9).value, default=0.0)
                registros.append(_construir_registro_base(
                    fecha=fecha,
                    periodo=str(ws.cell(r, 3).value or fecha[:7]),
                    nombre_mes=str(ws.cell(r, 4).value or ""),
                    hora=str(ws.cell(r, 5).value or "00:00"),
                    moneda=moneda,
                    catalogacion=str(ws.cell(r, 7).value or "VERDE").upper().strip(),
                    etapa_blindaje=str(ws.cell(r, 8).value or "1⭐ VERDE"),
                    precio_ini=precio_ini,
                    var_24h=_a_float(ws.cell(r, 10).value, default=0.0),
                    vol_1h=ws.cell(r, 11).value,
                    taker_buy=ws.cell(r, 12).value,
                    btc_ctx=str(ws.cell(r, 13).value or "LATERAL"),
                    precio_max=_a_float(ws.cell(r, 14).value, default=precio_ini),
                    max_subida=_a_float(ws.cell(r, 15).value, default=0.0),
                    max_dd=_a_float(ws.cell(r, 16).value, default=0.0),
                    tiempo_pico_h=_a_float(ws.cell(r, 17).value, default=0.0),
                    orden_mov=str(ws.cell(r, 18).value or "LATERAL"),
                    ret_24h=ws.cell(r, 19).value,
                    ret_48h=ws.cell(r, 20).value,
                    estructura_1d=str(ws.cell(r, 21).value or "1d"),
                    fib=ws.cell(r, 22).value,
                    rsi_1h=_a_float(ws.cell(r, 23).value, default=50.0),
                    resultado=str(ws.cell(r, 24).value or "EN_SEGUIMIENTO_30D"),
                    paso_pre_exp=str(ws.cell(r, 25).value or "NO"),
                    operada=str(ws.cell(r, 26).value or "NO"),
                    origen=str(ws.cell(r, 27).value or "HISTORICO_UNIFICADO"),
                    filtro_caida=str(ws.cell(r, 28).value or "OK"),
                    filtro_falso_verde=str(ws.cell(r, 29).value or "NO_FALSO_VERDE"),
                    recurrencia=int(_a_float(ws.cell(r, 30).value, default=1)),
                    rec_ley1=str(ws.cell(r, 31).value or "NO (<3)"),
                    escalada=str(ws.cell(r, 32).value or "NO (SOLO VERDE)"),
                    clasif_verde=str(ws.cell(r, 33).value or "POTENCIAL_SUBIDA (MEDIO)"),
                    entrega_pre_exp=str(ws.cell(r, 34).value or "RETENER_EN_CAZADOR"),
                    confluencia=str(ws.cell(r, 35).value or "NO"),
                    motivo_6_leyes=str(ws.cell(r, 36).value or ""),
                    ventana_subida=str(ws.cell(r, 37).value or "2-4 días"),
                ))
        except Exception:
            continue

    if isinstance(historial_perlas, dict):
        fichas_all = []
        for grupo_key in ("graduadas", "activas"):
            grp = historial_perlas.get(grupo_key)
            if isinstance(grp, dict):
                fichas_all.extend(grp.values())
            elif isinstance(grp, list):
                fichas_all.extend(grp)
        for f in fichas_all:
            if not isinstance(f, dict):
                continue
            mon = str(f.get("moneda") or "").strip().upper()
            fecha = str(f.get("fecha_inicio") or fecha_default or "")[:10]
            if not mon or not fecha or not es_moneda_historica_valida(mon):
                continue
            p_ini = _a_float(f.get("precio_inicio"), 0.0)
            p_max = max(_a_float(f.get("precio_max"), p_ini), p_ini)
            max_sub = ((p_max - p_ini) / p_ini) if p_ini > 0 else _a_float(f.get("avance_seq"), 0.0)
            grad = bool(f.get("graduada"))
            registros.append(_construir_registro_base(
                fecha=fecha,
                moneda=mon,
                catalogacion="ROJA" if grad else _normalizar_catalogacion(f),
                etapa_blindaje="3⭐⭐⭐ ROJO CERTIFICADO" if grad else str(f.get("etapa_blindaje") or "1⭐ VERDE"),
                precio_ini=p_ini,
                vol_1h=_a_float(f.get("vol_ratio_1h"), 1.0),
                precio_max=p_max,
                max_subida=max_sub,
                estructura_1d=str(f.get("estructura_1d") or "1d"),
                fib=_a_float(f.get("fib_30d"), 0.5),
                rsi_1h=_a_float(f.get("rsi_1h"), 50.0),
                paso_pre_exp="SÍ (Pre-Exp)" if grad else "NO",
                origen="historial_perlas.json",
                entrega_pre_exp="APROBADA_A_PRE_EXPLOSION" if grad else "RETENER_EN_CAZADOR",
                confluencia="SÍ (65.5%)" if grad else "NO",
                motivo_6_leyes=str(f.get("motivo") or ""),
                ventana_subida=str(f.get("ventana") or "2-4 días"),
            ))

    lista_gan = []
    if isinstance(ganadoras_raw, list):
        lista_gan = ganadoras_raw
    elif isinstance(ganadoras_raw, dict) and isinstance(ganadoras_raw.get("ganadoras"), list):
        lista_gan = ganadoras_raw.get("ganadoras")

    for g in lista_gan:
        if not isinstance(g, dict):
            continue
        mon = str(g.get("moneda") or "").strip().upper()
        fecha = str(g.get("fecha") or fecha_default or "")[:10]
        if not mon or not fecha or not es_moneda_historica_valida(mon):
            continue
        max_sub = _a_float(g.get("max_subida"), 0.08)
        if max_sub > 1.0:
            max_sub = max_sub / 100.0
        p_ini = _a_float(g.get("precio_inicio") or g.get("precio_ini"), 0.0)
        p_max = _a_float(g.get("precio_max"), p_ini * (1.0 + max_sub) if p_ini > 0 else 0.0)
        registros.append(_construir_registro_base(
            fecha=fecha,
            moneda=mon,
            catalogacion="ROJA",
            etapa_blindaje="3⭐⭐⭐ ROJO CERTIFICADO",
            precio_ini=p_ini,
            precio_max=p_max,
            max_subida=max(max_sub, UMBRAL_REBOTE_PCT),
            resultado=str(g.get("resultado") or "REBOTE_EXITOSO (>=+8%)"),
            paso_pre_exp="SÍ (Ganadoras)",
            origen="historial_ganadoras.json",
            entrega_pre_exp="APROBADA_A_PRE_EXPLOSION",
            confluencia="SÍ (65.5%)",
        ))

    return registros


def deduplicar_registros(registros):
    """
    [FIX V7.8.0] Deduplica por (fecha, moneda) respetando la jerarquía de color
    (ROJA > AMARILLA > VERDE) para evitar duplicados intradía cuando una moneda
    escala en el mismo día, fusionando las mejores métricas reales.
    """
    unicos = {}
    for reg in registros:
        clave = (reg["fecha"], reg["moneda"])
        if clave not in unicos:
            unicos[clave] = reg
        else:
            actual = unicos[clave]
            cat_act = str(actual.get("catalogacion") or "VERDE").upper()
            cat_reg = str(reg.get("catalogacion") or "VERDE").upper()
            if JERARQUIA_COLOR.get(cat_reg, 1) > JERARQUIA_COLOR.get(cat_act, 1):
                actual["catalogacion"] = cat_reg
                actual["etapa_blindaje"] = reg.get("etapa_blindaje") or actual["etapa_blindaje"]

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
            if str(reg.get("paso_pre_exp") or "").startswith("SÍ"):
                actual["paso_pre_exp"] = reg["paso_pre_exp"]
            if str(reg.get("entrega_pre_exp") or "") == "APROBADA_A_PRE_EXPLOSION":
                actual["entrega_pre_exp"] = "APROBADA_A_PRE_EXPLOSION"
                actual["confluencia"] = "SÍ (65.5%)"

    lista = list(unicos.values())
    lista.sort(key=lambda x: (x["fecha"], x["hora"], x["moneda"]))
    return lista


def completar_precios_historicos_cero(registros: list) -> list:
    """Rescata Precio Inicial ($) y Precio Máximo ($) en filas con $0.0000 usando velas 1d."""
    cache_velas = {}
    for r in registros:
        p_ini = _a_float(r.get("precio_ini"), 0.0)
        if p_ini > 0:
            continue
        mon = str(r.get("moneda") or "").strip().upper()
        fecha = str(r.get("fecha") or "")[:10]
        if not mon or not fecha:
            continue
        clave = (mon, fecha)
        if clave not in cache_velas:
            cache_velas[clave] = obtener_precio_historico_binance_1d(mon, fecha)
        p_hist = _a_float(cache_velas[clave], 0.0)
        if p_hist > 0:
            r["precio_ini"] = p_hist
            max_sub = _a_float(r.get("max_subida"), 0.0)
            if _a_float(r.get("precio_max"), 0.0) <= 0:
                r["precio_max"] = round(p_hist * (1.0 + max(max_sub, 0.0)), 8)
    return registros


def enriquecer_6_leyes_y_auditar(registros, precios_vivos: dict, hoy_dt: datetime, graduadas: dict = None):
    """
    Sincroniza los estados de graduación, 6 Leyes, trayectoria intradiaria real
    (velas 1h en señales recientes <=30d), retornos 24h/48h y clasificación de embudo.
    """
    graduadas_set = set(graduadas.keys()) if isinstance(graduadas, dict) else set()
    por_moneda = defaultdict(list)
    for r in registros:
        por_moneda[r["moneda"]].append(r)

    # Auditar con velas 1h las señales de los últimos 30 días (máximo 45 más recientes para cuidar API)
    tareas_velas = []
    for r in registros:
        p_ini = _a_float(r.get("precio_ini"), 0.0)
        if p_ini <= 0:
            continue
        try:
            hora_str = str(r.get("hora") or "00:00")[:5]
            f_dt = datetime.strptime(f"{r['fecha']} {hora_str}", "%Y-%m-%d %H:%M").replace(tzinfo=TZ_ART)
            dias_trans = (hoy_dt.date() - f_dt.date()).days
            if 0 <= dias_trans <= DIAS_SEGUIMIENTO_OBLIGATORIO:
                tareas_velas.append((r, f_dt, p_ini))
        except Exception:
            continue

    tareas_velas.sort(key=lambda t: t[1], reverse=True)
    trayectorias = {}
    if tareas_velas:
        with ThreadPoolExecutor(max_workers=6) as ex:
            futs = {
                ex.submit(auditar_trayectoria_velas_1h, r["moneda"], f_dt, p_ini, hoy_dt): id(r)
                for r, f_dt, p_ini in tareas_velas[:45]
            }
            for fut in as_completed(futs):
                rid = futs[fut]
                try:
                    res_t = fut.result()
                    if res_t:
                        trayectorias[rid] = res_t
                except Exception:
                    continue

    for moneda, items in por_moneda.items():
        dias_distintos = len({x["fecha"] for x in items if x.get("fecha")})
        rep = max(dias_distintos, 1)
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

        es_moneda_graduada = (
            moneda in graduadas_set
            or any(str(it.get("entrega_pre_exp") or "") == "APROBADA_A_PRE_EXPLOSION" for it in items)
            or any(str(it.get("paso_pre_exp") or "").startswith("SÍ") for it in items)
        )

        for x in items:
            x["recurrencia"] = rep
            x["rec_ley1"] = "SI (>=3)" if rep >= 3 else "NO (<3)"
            x["escalada"] = escalada_txt

            try:
                hora_str = str(x.get("hora") or "00:00")[:5]
                f_dt = datetime.strptime(f"{x['fecha']} {hora_str}", "%Y-%m-%d %H:%M").replace(tzinfo=TZ_ART)
                delta_h = max((hoy_dt - f_dt).total_seconds() / 3600.0, 0.0)
                dias_trans = max((hoy_dt.date() - f_dt.date()).days, 0)
            except Exception:
                delta_h = 720.0
                dias_trans = 30

            # Aplicar auditoría intradiaria por velas 1h si está disponible
            tray = trayectorias.get(id(x))
            if tray:
                if _a_float(tray["precio_max"]) > _a_float(x.get("precio_max"), 0.0):
                    x["precio_max"] = tray["precio_max"]
                    x["max_subida"] = tray["max_subida"]
                    x["tiempo_pico_h"] = tray["tiempo_pico_h"]
                if _a_float(tray["max_dd"]) < _a_float(x.get("max_dd"), 0.0):
                    x["max_dd"] = tray["max_dd"]
                if tray.get("orden_mov") in ("SUBIÓ PRIMERO", "CAYÓ PRIMERO"):
                    x["orden_mov"] = tray["orden_mov"]
                if tray.get("ret_24h") is not None:
                    x["ret_24h"] = tray["ret_24h"]
                if tray.get("ret_48h") is not None:
                    x["ret_48h"] = tray["ret_48h"]

            p_vivo = _a_float(precios_vivos.get(moneda), default=0.0)
            p_ini = _a_float(x.get("precio_ini"), default=0.0)
            if p_vivo > 0 and p_ini > 0:
                ret_actual = round((p_vivo - p_ini) / p_ini, 6)
                if dias_trans <= DIAS_SEGUIMIENTO_OBLIGATORIO:
                    if p_vivo > _a_float(x.get("precio_max"), default=p_ini):
                        x["precio_max"] = p_vivo
                        x["max_subida"] = round((p_vivo - p_ini) / p_ini, 6)
                        if delta_h > 0:
                            x["tiempo_pico_h"] = round(delta_h, 1)
                    if ret_actual < _a_float(x.get("max_dd"), default=0.0):
                        x["max_dd"] = ret_actual

                if delta_h >= 24.0 and x.get("ret_24h") is None:
                    x["ret_24h"] = ret_actual
                if delta_h >= 48.0 and x.get("ret_48h") is None:
                    x["ret_48h"] = ret_actual

            p_max_cur = max(_a_float(x.get("precio_max"), p_ini), p_ini)
            x["precio_max"] = p_max_cur
            if p_ini > 0:
                sub_desde_pmax = round((p_max_cur - p_ini) / p_ini, 6)
                if sub_desde_pmax > _a_float(x.get("max_subida"), 0.0):
                    x["max_subida"] = sub_desde_pmax

            max_sub = _a_float(x.get("max_subida"), default=0.0)
            max_dd = _a_float(x.get("max_dd"), default=0.0)
            falso_verde = str(x.get("filtro_falso_verde") or "NO_FALSO_VERDE")

            orden_actual = str(x.get("orden_mov") or "LATERAL").upper()
            if orden_actual not in ("SUBIÓ PRIMERO", "CAYÓ PRIMERO"):
                if max_sub >= 0.04 and max_dd > STOP_OPTIMO_CALIBRADO:
                    x["orden_mov"] = "SUBIÓ PRIMERO"
                elif max_dd <= STOP_OPTIMO_CALIBRADO and max_sub < 0.04:
                    x["orden_mov"] = "CAYÓ PRIMERO"
                else:
                    x["orden_mov"] = "LATERAL"

            if max_sub >= OBJETIVO_GANADORA_PCT:
                x["resultado"] = "GANADORA_OBJETIVO (>=+10%)"
                x["paso_pre_exp"] = "SÍ (Ganadoras)"
            elif max_sub >= UMBRAL_REBOTE_PCT:
                x["resultado"] = "REBOTE_EXITOSO (>=+8%)"
                x["paso_pre_exp"] = "SÍ (Ganadoras)"
            elif dias_trans <= DIAS_SEGUIMIENTO_OBLIGATORIO and (
                str(x.get("resultado", "")).startswith("EN_") or x.get("resultado") == "LATERAL_SIN_IMPULSO"
            ):
                x["resultado"] = f"EN_SEGUIMIENTO_30D (Día {dias_trans}/30)"
            elif max_sub >= 0.04:
                x["resultado"] = "AVANCE_MODERADO (+4% a +8%)"
            elif max_dd <= -0.07:
                x["resultado"] = "INVALIDADA (<-7%)"
            elif dias_trans > DIAS_SEGUIMIENTO_OBLIGATORIO and str(x.get("resultado", "")).startswith("EN_SEGUIMIENTO"):
                x["resultado"] = "LATERAL_SIN_IMPULSO"

            # Sincronización estricta de clasificación de embudo (6 Leyes)
            if (max_dd <= -0.08 or falso_verde.startswith("FALSO_VERDE")) and not es_moneda_graduada:
                x["filtro_caida"] = "CAIDA_LIBRE" if max_dd <= -0.08 else "OK"
                if not falso_verde.startswith("FALSO_VERDE"):
                    x["filtro_falso_verde"] = "FALSO_VERDE_CAIDA"
                x["clasif_verde"] = "FALSO_VERDE / DESCARTAR"
                x["entrega_pre_exp"] = "DESCARTADA_MALEZA"
                x["confluencia"] = "NO"
                x["motivo_6_leyes"] = f"Bloqueada: {x['filtro_falso_verde']}"
            elif es_moneda_graduada or (rep >= 3 and tiene_roja) or max_sub >= UMBRAL_REBOTE_PCT:
                x["clasif_verde"] = "POTENCIAL_SUBIDA (ALTA >=90%)"
                x["entrega_pre_exp"] = "APROBADA_A_PRE_EXPLOSION"
                x["confluencia"] = "SÍ (65.5%)"
                if not str(x.get("paso_pre_exp") or "").startswith("SÍ"):
                    x["paso_pre_exp"] = "SÍ (Pre-Exp)"
                x["motivo_6_leyes"] = "Cumple 6 Leyes + Limpieza Rojo (>=90%) -> Pasa a Pre-Explosión Verde"
            else:
                x["clasif_verde"] = "POTENCIAL_SUBIDA (MEDIO)"
                x["entrega_pre_exp"] = "RETENER_EN_CAZADOR"
                if str(x.get("confluencia") or "").startswith("SÍ"):
                    x["confluencia"] = "SÍ (65.5%)"
                else:
                    x["confluencia"] = "NO"
                if not x.get("motivo_6_leyes"):
                    x["motivo_6_leyes"] = "En seguimiento 30d; aguarda confirmación Rojo >=90%"

    return registros


def hidratar_fichas_desde_registros_maestros(
    activas: dict,
    graduadas: dict,
    todos_registros: list,
    precios_vivos: dict,
    hoy_dt: datetime,
):
    """Completa precios reales y tiempo al pico verdadero desde `3_REGISTRO_MAESTRO`."""
    por_moneda = defaultdict(list)
    for reg in todos_registros:
        mon = str(reg.get("moneda") or "").strip().upper()
        if mon:
            por_moneda[mon].append(reg)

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

                if _a_float(f.get("precio_inicio"), 0.0) <= 0 or (
                    f_det_hist and str(f.get("fecha_inicio") or "")[:10] > f_det_hist
                ):
                    f["precio_inicio"] = p_det_hist
                    if f_det_hist:
                        f["fecha_inicio"] = f_det_hist

                if str(f.get("estructura_1d") or "1d") == "1d" and primero.get("estructura_1d"):
                    f["estructura_1d"] = str(primero.get("estructura_1d"))

                grad_rows = [
                    x for x in items
                    if str(x.get("origen") or "") == "historial_ganadoras.json"
                    or "ROJO CERTIFICADO" in str(x.get("etapa_blindaje") or "")
                    or str(x.get("paso_pre_exp") or "").startswith("SÍ")
                    or str(x.get("catalogacion") or "") == "ROJA"
                ]
                grad_validos = [x for x in grad_rows if _a_float(x.get("precio_ini"), 0.0) > 0]

                if grad_validos:
                    fg = grad_validos[0]
                    if _a_float(f.get("precio_graduacion"), 0.0) <= 0:
                        f["precio_graduacion"] = _a_float(fg.get("precio_ini"), 0.0)
                        f["fecha_graduacion"] = str(fg.get("fecha") or f.get("fecha_graduacion") or f["fecha_inicio"])[:10]
                elif grad_rows and _a_float(f.get("precio_graduacion"), 0.0) <= 0:
                    fecha_g_obj = str(grad_rows[0].get("fecha") or f.get("fecha_graduacion") or f["fecha_inicio"])[:10]
                    f["fecha_graduacion"] = fecha_g_obj
                    mismo_dia = [x for x in validos if str(x.get("fecha") or "")[:10] == fecha_g_obj]
                    if mismo_dia:
                        f["precio_graduacion"] = _a_float(mismo_dia[0].get("precio_ini"), 0.0)
                    else:
                        p_kline = obtener_precio_historico_binance_1d(mon, fecha_g_obj)
                        if p_kline > 0:
                            f["precio_graduacion"] = p_kline
                        else:
                            dt_obj = _parse_dt(fecha_g_obj)
                            cercano = min(validos, key=lambda x: abs((_parse_dt(x["fecha"], x.get("hora")) - dt_obj).total_seconds()))
                            f["precio_graduacion"] = _a_float(cercano.get("precio_ini"), 0.0)

                p_vivo = _a_float(precios_vivos.get(mon), default=0.0)
                if p_vivo > 0:
                    f["precio_actual"] = p_vivo
                elif _a_float(f.get("precio_actual"), 0.0) <= 0:
                    f["precio_actual"] = _a_float(validos[-1].get("precio_ini"), 0.0)

                f_det_actual = str(f.get("fecha_inicio") or f_det_hist)[:10]
                desde_det = [x for x in items if str(x.get("fecha") or "")[:10] >= f_det_actual]
                max_maestro = max((_a_float(x.get("precio_max"), 0.0) for x in desde_det), default=0.0)
                f["precio_max"] = max(
                    _a_float(f.get("precio_max"), 0.0),
                    _a_float(f.get("precio_inicio"), 0.0),
                    _a_float(f.get("precio_graduacion"), 0.0),
                    _a_float(f.get("precio_actual"), 0.0),
                    max_maestro,
                )

                if items[-1].get("escalada"):
                    f["escalada"] = str(items[-1]["escalada"])

                tp_hist = [_a_float(x.get("tiempo_pico_h"), 0.0) for x in desde_det if _a_float(x.get("tiempo_pico_h"), 0.0) > 0]
                if tp_hist:
                    t_horas = round(max(tp_hist), 1)
                elif _a_float(f.get("tiempo_pico_h"), 0.0) > 0:
                    t_horas = round(_a_float(f.get("tiempo_pico_h"), 0.0), 1)
                else:
                    dt_d = _parse_dt(f.get("fecha_inicio"), primero.get("hora", "00:00"))
                    dt_g = _parse_dt(f.get("fecha_graduacion") or f.get("fecha_inicio"))
                    t_horas = round(max((dt_g - dt_d).total_seconds() / 3600.0, 0.0), 1)
                f["tiempo_pico_h"] = t_horas
                f["tiempo_pico_d"] = round(t_horas / 24.0, 2)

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
                prob_v = max(_a_float(f.get("prob_ia"), 91.0), UMBRAL_PROB_GRADUACION)
                f["prob_ia"] = prob_v
                f["catalogacion"] = "ROJA"
                f["etapa_blindaje"] = "3⭐⭐⭐ ROJO CERTIFICADO"
                f["graduada"] = True
                dias_g = min(int(_a_float(f.get("dias_radar"), 0)), DIAS_SEGUIMIENTO_OBLIGATORIO)
                f["accion_matriz"] = "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO"
                f["dictamen"] = (
                    f"🛡️ Graduada a Pre-Explosión Verde (3⭐⭐⭐ ROJO CERTIFICADO • Prob {prob_v:.1f}% >= 90% • Día {dias_g}/30)"
                )


def actualizar_fichas_seguimiento_global(activas: dict, graduadas: dict, precios_vivos: dict, hoy_dt: datetime):
    """Mantiene al día precios, picos y días de seguimiento 30D de TODAS las fichas guardadas."""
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
                    f["tiempo_pico_h"] = horas
                    f["tiempo_pico_d"] = round(horas / 24.0, 2)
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
                try:
                    f_dt = datetime.strptime(str(f.get("fecha_inicio"))[:10], "%Y-%m-%d").replace(tzinfo=TZ_ART)
                    horas = round(max((hoy_dt - f_dt).total_seconds() / 3600.0, 0.0), 1)
                    f["tiempo_pico_h"] = horas
                    f["tiempo_pico_d"] = round(horas / 24.0, 2)
                except Exception:
                    pass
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
        f["dictamen"] = (
            f"⏳ {_etapa_radar_masculina(cat).title()} en Limpieza "
            f"({etapa_blindaje} • Prob {prob_ia:.1f}% < 90% • Día {f.get('dias_radar', 0)}/30)"
        )


def consolidar_ganadoras_unificadas(ganadoras_raw, todos_registros: list) -> dict:
    base_items = []
    if isinstance(ganadoras_raw, list):
        base_items.extend([x for x in ganadoras_raw if isinstance(x, dict)])
    elif isinstance(ganadoras_raw, dict) and isinstance(ganadoras_raw.get("ganadoras"), list):
        base_items.extend([x for x in ganadoras_raw.get("ganadoras") if isinstance(x, dict)])

    for r in todos_registros:
        max_sub = _a_float(r.get("max_subida"), 0.0)
        if max_sub >= UMBRAL_REBOTE_PCT:
            base_items.append({
                "moneda": r["moneda"],
                "fecha": r["fecha"],
                "precio_inicio": _a_float(r.get("precio_ini"), 0.0),
                "precio_max": _a_float(r.get("precio_max"), 0.0),
                "max_subida": round(max_sub, 6),
                "resultado": r["resultado"],
            })

    dedup = {}
    for g in base_items:
        mon = str(g.get("moneda") or "").strip().upper()
        if not mon or not es_moneda_historica_valida(mon):
            continue
        fecha = str(g.get("fecha") or "")[:10]
        sub = _a_float(g.get("max_subida"), 0.0)
        if sub > 1.0:
            sub = sub / 100.0
        clave = (mon, fecha)
        if clave not in dedup or sub > _a_float(dedup[clave].get("max_subida"), 0.0):
            dedup[clave] = {
                "moneda": mon,
                "fecha": fecha,
                "precio_inicio": _a_float(g.get("precio_inicio"), 0.0),
                "precio_max": _a_float(g.get("precio_max"), 0.0),
                "max_subida": round(sub, 6),
                "resultado": str(
                    g.get("resultado")
                    or ("GANADORA_OBJETIVO (>=+10%)" if sub >= OBJETIVO_GANADORA_PCT else "REBOTE_EXITOSO (>=+8%)")
                ),
            }

    orden = sorted(dedup.values(), key=lambda x: (x["fecha"], -_a_float(x["max_subida"]), x["moneda"]))
    return {"ganadoras": orden}


# ==============================================================================
# EVALUADOR DE FÓRMULAS EXCEL & INYECCIÓN DE CACHÉ XML (ROBUSTO V7.8.0)
# ==============================================================================
MAX_EVAL_DEPTH = 45


def _cumple_criterio_excel(val, crit) -> bool:
    if crit is None:
        return val is None
    if isinstance(crit, (int, float)) and not isinstance(crit, bool):
        return isinstance(val, (int, float)) and not isinstance(val, bool) and abs(float(val) - float(crit)) < 1e-9

    s = str(crit).strip()
    m = re.match(r"^(>=|<=|<>|>|<|=)\s*(-?\d+(?:\.\d+)?)$", s)
    if m:
        op, num_str = m.group(1), m.group(2)
        if not isinstance(val, (int, float)) or isinstance(val, bool):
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
            return v < n + 1e-12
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
    m = re.match(r"^\$?([A-Z]+)\$?(\d+)$", (ref or "").strip(), re.IGNORECASE)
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


def _encontrar_op_top_level(expr: str, ops: tuple):
    """Busca el último operador aritmético binario a nivel superior (respeta asociatividad izquierda)."""
    in_q = False
    depth = 0
    cand_pos = -1
    cand_ch = None
    for i, ch in enumerate(expr):
        if ch == '"':
            in_q = not in_q
        elif not in_q:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif depth == 0 and ch in ops and i > 0:
                prev = expr[:i].rstrip()
                if prev and prev[-1] not in ("+", "-", "*", "/", "(", ",", "=", "<", ">"):
                    cand_pos = i
                    cand_ch = ch
    return cand_pos, cand_ch


def _split_comparacion_top_level(cond_expr: str):
    in_q = False
    depth = 0
    i = 0
    n = len(cond_expr)
    while i < n:
        ch = cond_expr[i]
        if ch == '"':
            in_q = not in_q
        elif not in_q:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif depth == 0:
                two = cond_expr[i:i + 2]
                if two in (">=", "<=", "<>"):
                    return cond_expr[:i].strip(), two, cond_expr[i + 2:].strip()
                if ch in ("=", ">", "<"):
                    return cond_expr[:i].strip(), ch, cond_expr[i + 1:].strip()
        i += 1
    return None, None, None


def _eval_cond(wb, ws, cache: dict, cond_expr: str, _depth: int = 0, _visiting=None) -> bool:
    if _depth > MAX_EVAL_DEPTH:
        return False
    c = (cond_expr or "").strip()
    if not c:
        return False

    left_raw, op, right_raw = _split_comparacion_top_level(c)
    if op is not None:
        lv = _eval_token(wb, ws, cache, left_raw, _depth + 1, _visiting)
        rv = _eval_token(wb, ws, cache, right_raw, _depth + 1, _visiting)
        if isinstance(lv, (int, float)) and not isinstance(lv, bool) and isinstance(rv, (int, float)) and not isinstance(rv, bool):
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


def _eval_averageifs(wb, ws, cache: dict, raw_args: str, _depth: int = 0, _visiting=None) -> float:
    args = _split_args(raw_args)
    if len(args) < 3 or (len(args) - 1) % 2 != 0:
        return 0.0
    avg_vals = _resolve_range(wb, ws, args[0], cache, _depth + 1, _visiting)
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

    if not avg_vals or not rangos_vals:
        return 0.0
    n = min([len(avg_vals)] + [len(r) for r in rangos_vals])
    nums = []
    for idx in range(n):
        if all(_cumple_criterio_excel(rangos_vals[p][idx], criterios[p]) for p in range(len(rangos_vals))):
            v = avg_vals[idx]
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                nums.append(float(v))
    return round(sum(nums) / len(nums), 6) if nums else 0.0


def _desenvolver_parentesis(expr: str) -> str:
    t = (expr or "").strip()
    while t.startswith("(") and t.endswith(")"):
        depth, in_q, bal = 0, False, True
        for i, ch in enumerate(t):
            if ch == '"':
                in_q = not in_q
            elif not in_q:
                if ch == "(":
                    depth += 1
                elif ch == ")":
                    depth -= 1
                if depth == 0 and i < len(t) - 1:
                    bal = False
                    break
        if bal:
            t = t[1:-1].strip()
        else:
            break
    return t


def _eval_token(wb, ws, cache: dict, tok: str, _depth: int = 0, _visiting=None):
    if _visiting is None:
        _visiting = set()
    if _depth > MAX_EVAL_DEPTH:
        return 0

    t = _desenvolver_parentesis(tok)
    if not t:
        return 0

    if len(t) >= 2 and t.startswith('"') and t.endswith('"'):
        return t[1:-1]

    if re.match(r"^-?\d+(?:\.\d+)?$", t):
        return float(t) if "." in t else int(t)

    if t.startswith("-") and len(t) > 1 and not t[1].isdigit():
        sub_v = _eval_token(wb, ws, cache, t[1:], _depth + 1, _visiting)
        if isinstance(sub_v, (int, float)) and not isinstance(sub_v, bool):
            return -sub_v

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
                next_vis = set(_visiting)
                next_vis.add(key)
                val = _eval_formula(wb, target_ws, cache, raw, _depth + 1, next_vis)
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
            next_vis = set(_visiting)
            next_vis.add(key)
            val = _eval_formula(wb, ws, cache, raw, _depth + 1, next_vis)
            cache[key] = val
            return val
        return raw

    if re.match(r"^[A-Za-z0-9_]+\(.*\)$", t) or _encontrar_op_top_level(t, ("+", "-", "*", "/"))[0] != -1:
        return _eval_formula(wb, ws, cache, "=" + t, _depth + 1, _visiting)

    return t


def _eval_formula(wb, ws, cache: dict, formula: str, _depth: int = 0, _visiting=None):
    if _visiting is None:
        _visiting = set()
    if _depth > MAX_EVAL_DEPTH:
        return 0

    f = (formula or "").strip()
    if not f.startswith("="):
        return f

    body = _desenvolver_parentesis(f[1:])
    if not body:
        return 0

    if len(body) >= 2 and body.startswith('"') and body.endswith('"'):
        return body[1:-1]

    if re.match(r"^-?\d+(?:\.\d+)?$", body):
        return float(body) if "." in body else int(body)

    op_pos, op_ch = _encontrar_op_top_level(body, ("+", "-"))
    if op_pos == -1:
        op_pos, op_ch = _encontrar_op_top_level(body, ("*", "/"))

    if op_pos != -1:
        left_expr = body[:op_pos].strip()
        right_expr = body[op_pos + 1:].strip()
        lv = _eval_formula(wb, ws, cache, "=" + left_expr, _depth + 1, _visiting)
        rv = _eval_formula(wb, ws, cache, "=" + right_expr, _depth + 1, _visiting)
        if isinstance(lv, (int, float)) and not isinstance(lv, bool) and isinstance(rv, (int, float)) and not isinstance(rv, bool):
            a, b = float(lv), float(rv)
            if op_ch == "+":
                return round(a + b, 6)
            if op_ch == "-":
                return round(a - b, 6)
            if op_ch == "*":
                return round(a * b, 6)
            if op_ch == "/":
                return round(a / b, 6) if b != 0 else 0
        return 0

    upper_body = body.upper()

    if upper_body.startswith("ROUND(") and body.endswith(")"):
        args = _split_args(body[6:-1])
        if len(args) >= 2:
            val = _eval_formula(wb, ws, cache, "=" + args[0], _depth + 1, _visiting)
            dig = int(_a_float(_eval_token(wb, ws, cache, args[1], _depth + 1, _visiting), 0))
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                return round(float(val), dig)
        return 0

    if upper_body.startswith("ABS(") and body.endswith(")"):
        val = _eval_formula(wb, ws, cache, "=" + body[4:-1], _depth + 1, _visiting)
        return abs(float(val)) if isinstance(val, (int, float)) and not isinstance(val, bool) else 0

    if upper_body.startswith("MIN(") and body.endswith(")"):
        vals = _resolve_range(wb, ws, body[4:-1], cache, _depth + 1, _visiting)
        nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        return min(nums) if nums else 0

    if upper_body.startswith("MAX(") and body.endswith(")"):
        vals = _resolve_range(wb, ws, body[4:-1], cache, _depth + 1, _visiting)
        nums = [float(v) for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        return max(nums) if nums else 0

    if upper_body.startswith("ROW(") and body.endswith(")"):
        inner = body[4:-1].strip()
        if not inner:
            return 5
        _, r = _parse_cell_ref(inner)
        return r or 5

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

            chosen = args[1] if cond_ok else (args[2] if len(args) >= 3 else "0")
            return _eval_token(wb, ws, cache, chosen.strip(), _depth + 1, _visiting)
        return 0

    if upper_body.startswith("COUNTIFS(") and body.endswith(")"):
        return _eval_countifs(wb, ws, cache, body[9:-1], _depth + 1, _visiting)

    if upper_body.startswith("COUNTIF(") and body.endswith(")"):
        args = _split_args(body[8:-1])
        if len(args) == 2:
            vals = _resolve_range(wb, ws, args[0], cache, _depth + 1, _visiting)
            crit_raw = args[1].strip()
            crit = (
                crit_raw[1:-1]
                if len(crit_raw) >= 2 and crit_raw.startswith('"') and crit_raw.endswith('"')
                else _eval_token(wb, ws, cache, crit_raw, _depth + 1, _visiting)
            )
            return sum(1 for v in vals if _cumple_criterio_excel(v, crit))
        return 0

    if upper_body.startswith("AVERAGEIFS(") and body.endswith(")"):
        return _eval_averageifs(wb, ws, cache, body[11:-1], _depth + 1, _visiting)

    if upper_body.startswith("AVERAGEIF(") and body.endswith(")"):
        args = _split_args(body[10:-1])
        if len(args) >= 2:
            rng_vals = _resolve_range(wb, ws, args[0], cache, _depth + 1, _visiting)
            crit_raw = args[1].strip()
            crit = (
                crit_raw[1:-1]
                if len(crit_raw) >= 2 and crit_raw.startswith('"') and crit_raw.endswith('"')
                else _eval_token(wb, ws, cache, crit_raw, _depth + 1, _visiting)
            )
            avg_vals = _resolve_range(wb, ws, args[2] if len(args) >= 3 else args[0], cache, _depth + 1, _visiting)
            n = min(len(rng_vals), len(avg_vals))
            nums = [
                float(avg_vals[i])
                for i in range(n)
                if _cumple_criterio_excel(rng_vals[i], crit)
                and isinstance(avg_vals[i], (int, float))
                and not isinstance(avg_vals[i], bool)
            ]
            return round(sum(nums) / len(nums), 6) if nums else 0
        return 0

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

    return _eval_token(wb, ws, cache, body, _depth + 1, _visiting)


def inyectar_cache_formulas_xlsx(ruta_xlsx: str):
    if not os.path.exists(ruta_xlsx):
        return
    try:
        wb = openpyxl.load_workbook(ruta_xlsx, data_only=False)
    except Exception:
        return

    cache = {}
    evaluados_por_hoja = defaultdict(dict)

    orden_hojas = [h for h in ("3_REGISTRO_MAESTRO", "2_RADAR_ACTIVO_IA", "7_SEGUIMIENTO_GRADUADAS_30D") if h in wb.sheetnames]
    for h in wb.sheetnames:
        if h not in orden_hojas:
            orden_hojas.append(h)

    for sh_name in orden_hojas:
        ws = wb[sh_name]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if isinstance(val, str) and val.startswith("="):
                    if val.upper().startswith("=IF(B") and "ROW()-4" in val.upper():
                        res = r - 4
                    else:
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
# CONSTRUCCIÓN COMPLETA DE LAS 7 HOJAS (ESTRUCTURA INTEGRAL DEL LIBRO ÚNICO)
# ==============================================================================
def estilizar_cabecera(ws, titulo: str, subtitulo: str, max_cols: int):
    ws.views.sheetView[0].showGridLines = True
    fill_navy = PatternFill("solid", fgColor="1B2A4A")
    fill_sub = PatternFill("solid", fgColor="2C3E50")
    font_title = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9, italic=True, color="E2E8F0")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_cols)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_cols)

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


def estilizar_fila_headers(ws, row_idx: int, headers: list, fill_hex="243B53"):
    fill_hdr = PatternFill("solid", fgColor=fill_hex)
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.row_dimensions[row_idx].height = 24
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row_idx, idx, h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.border = borde
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def estilizar_seccion_banner(ws, row_idx: int, texto: str, max_cols: int):
    ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=max_cols)
    c = ws.cell(row_idx, 1, texto)
    c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor="1E3A5F")
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row_idx].height = 21


def _generar_lista_periodos_dinamica(registros: list, periodo_actual: str) -> list:
    periodos_set = {
        str(r.get("periodo") or "")[:7]
        for r in registros
        if re.match(r"^\d{4}-\d{2}$", str(r.get("periodo") or "")[:7])
    }
    if re.match(r"^\d{4}-\d{2}$", periodo_actual):
        periodos_set.add(periodo_actual)
    if not periodos_set:
        periodos_set = {"2026-10", "2026-11", "2026-12"}
    periodos_ord = sorted(periodos_set)
    return [(p, _formatear_nombre_mes(p)) for p in periodos_ord]


def construir_workbook_7_hojas(
    ruta_xlsx: str,
    registros: list,
    activas_list: list,
    graduadas_list: list,
    precios_vivos: dict,
    btc_ctx: str,
    ahora_str: str,
    periodo_actual: str,
):
    wb = openpyxl.Workbook()
    ws_1 = wb.active
    ws_1.title = "1_RESUMEN_MENSUAL_IA"
    ws_2 = wb.create_sheet("2_RADAR_ACTIVO_IA")
    ws_3 = wb.create_sheet("3_REGISTRO_MAESTRO")
    ws_4 = wb.create_sheet("4_RANKING_MONEDAS")
    ws_5 = wb.create_sheet("5_AUDITORIA_SETUPS")
    ws_6 = wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")
    ws_7 = wb.create_sheet("7_SEGUIMIENTO_GRADUADAS_30D")

    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_roja = PatternFill("solid", fgColor="FEE2E2")
    fill_amar = PatternFill("solid", fgColor="FEF3C7")
    fill_verd = PatternFill("solid", fgColor="DCFCE7")
    fill_total = PatternFill("solid", fgColor="E2E8F0")
    thin = Side(border_style="thin", color="CBD5E1")
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)

    max_ref_row = max(5, 4 + len(registros))

    # --------------------------------------------------------------------------
    # HOJA 3: 3_REGISTRO_MAESTRO (37 columnas completas)
    # --------------------------------------------------------------------------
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
    estilizar_cabecera(
        ws_3,
        "CAZADOR TÁCTICO • REGISTRO MAESTRO UNIFICADO (TELEGRAM HISTÓRICO + AUDITORÍA MULTI-TF BINANCE)",
        f"Base única consolidada, deduplicada y auditada ({len(registros):,} señales únicas • Actualizado: {ahora_str} ART • BTC: {btc_ctx}).",
        len(headers_3),
    )
    estilizar_fila_headers(ws_3, 4, headers_3)
    ws_3.freeze_panes = "G5"
    ws_3.auto_filter.ref = f"A4:{get_column_letter(len(headers_3))}4"

    for idx, r in enumerate(registros, start=1):
        fila = 4 + idx
        cat = str(r.get("catalogacion") or "VERDE").upper()
        ret24 = r.get("ret_24h")
        ret48 = r.get("ret_48h")
        vals = [
            idx, r.get("fecha"), r.get("periodo"), r.get("nombre_mes"), r.get("hora"),
            r.get("moneda"), cat, r.get("etapa_blindaje"), _a_float(r.get("precio_ini")),
            _a_float(r.get("var_24h")), _a_float(r.get("vol_1h"), 1.0), _a_float(r.get("taker_buy"), 50.0),
            r.get("btc_ctx"), _a_float(r.get("precio_max")),
            f"=IF(I{fila}>0,(N{fila}-I{fila})/I{fila},{_a_float(r.get('max_subida'))})",
            _a_float(r.get("max_dd")), _a_float(r.get("tiempo_pico_h")), r.get("orden_mov"),
            _a_float(ret24) if ret24 is not None else None,
            _a_float(ret48) if ret48 is not None else None,
            r.get("estructura_1d"), _a_float(r.get("fib"), 0.5),
            _a_float(r.get("rsi_1h"), 50.0), r.get("resultado"), r.get("paso_pre_exp"),
            r.get("operada"), r.get("origen"), r.get("filtro_caida"), r.get("filtro_falso_verde"),
            int(_a_float(r.get("recurrencia"), 1)), r.get("rec_ley1"), r.get("escalada"),
            r.get("clasif_verde"), r.get("entrega_pre_exp"), r.get("confluencia"),
            r.get("motivo_6_leyes"), r.get("ventana_subida"),
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_3.cell(fila, c_i, v)
            c.border = borde
            c.font = Font(name="Calibri", size=9, color="0F172A")
            if c_i == 7:
                c.fill = fill_roja if cat == "ROJA" else (fill_amar if cat == "AMARILLA" else fill_verd)
                c.alignment = Alignment(horizontal="center")
            elif idx % 2 == 0:
                c.fill = fill_zebra
            if c_i in (9, 14):
                c.number_format = "0.000000"
            elif c_i in (15, 16, 19, 20):
                c.number_format = "0.00%"

    # --------------------------------------------------------------------------
    # HOJA 1: 1_RESUMEN_MENSUAL_IA (3 BLOQUES COMPLETOS + PERÍODOS DINÁMICOS)
    # --------------------------------------------------------------------------
    meses_filas = _generar_lista_periodos_dinamica(registros, periodo_actual)
    primer_per = meses_filas[0][1]
    ultimo_per = meses_filas[-1][1]

    estilizar_cabecera(
        ws_1,
        "CAZADOR TÁCTICO • PANEL EJECUTIVO & RESUMEN MENSUAL IA (MULTI-TEMPORALIDAD + AUDITORÍA 30D)",
        f"Consolidación automática de '3_REGISTRO_MAESTRO' ({len(registros):,} señales únicas auditadas). Cambiá el período en B4 para inspeccionar cualquier mes.",
        16,
    )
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

    fila_ini_mes = 11
    fila_fin_mes = 10 + len(meses_filas)
    fila_tot_mes = fila_fin_mes + 1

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
        h_cell.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        h_cell.fill = PatternFill("solid", fgColor="243B53")
        h_cell.alignment = Alignment(horizontal="center", vertical="center")

        v_cell = ws_1.cell(7, col_start, formula_kpi)
        v_cell.font = Font(name="Calibri", size=12, bold=True, color="0F172A")
        v_cell.fill = PatternFill("solid", fgColor="F1F5F9")
        v_cell.alignment = Alignment(horizontal="center", vertical="center")
        v_cell.number_format = num_fmt
        for cc in (col_start, col_start + 1):
            ws_1.cell(6, cc).border = borde
            ws_1.cell(7, cc).border = borde

    ws_1.row_dimensions[8].height = 10

    estilizar_seccion_banner(
        ws_1,
        9,
        f"1. TABLA MAESTRA MENSUAL DE DATOS REALES (EVOLUCIÓN HISTÓRICA {primer_per.upper()} – {ultimo_per.upper()})",
        16,
    )
    headers_1 = [
        "Período", "Mes", "Total Señales", "Verdes", "Amarillas", "Rojas",
        "% Verdes", "Subida Máx. Prom.", "Caída DD Prom.", "Tiempo Pico Prom.",
        "Subió 1° (%)", "Vol. 1h Prom.", "Taker Buy Prom.", "Señales >= +8%",
        "Tasa Éxito >= +8%", "Pasaron Pre-Exp / Gan"
    ]
    estilizar_fila_headers(ws_1, 10, headers_1)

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
            cell = ws_1.cell(fila, c_i)
            cell.border = borde
            cell.font = Font(name="Calibri", size=10)

    ws_1.cell(fila_tot_mes, 1, "ACUM.")
    ws_1.cell(fila_tot_mes, 2, "TOTAL HISTÓRICO")
    ws_1.cell(fila_tot_mes, 3, f"=SUM(C{fila_ini_mes}:C{fila_fin_mes})")
    ws_1.cell(fila_tot_mes, 4, f"=SUM(D{fila_ini_mes}:D{fila_fin_mes})")
    ws_1.cell(fila_tot_mes, 5, f"=SUM(E{fila_ini_mes}:E{fila_fin_mes})")
    ws_1.cell(fila_tot_mes, 6, f"=SUM(F{fila_ini_mes}:F{fila_fin_mes})")
    ws_1.cell(fila_tot_mes, 7, f"=IF(C{fila_tot_mes}=0,0,D{fila_tot_mes}/C{fila_tot_mes})").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 8, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row}),0)").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 9, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!$P$5:$P${max_ref_row}),0)").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 10, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!$Q$5:$Q${max_ref_row}),0)").number_format = "0.0"
    ws_1.cell(fila_tot_mes, 11, f"=IF(C{fila_tot_mes}=0,0,COUNTIF('3_REGISTRO_MAESTRO'!$R$5:$R${max_ref_row},\"SUBIÓ PRIMERO\")/C{fila_tot_mes})").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 12, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!$K$5:$K${max_ref_row}),0)").number_format = "0.00"
    ws_1.cell(fila_tot_mes, 13, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!$L$5:$L${max_ref_row}),0)").number_format = "0.0"
    ws_1.cell(fila_tot_mes, 14, f"=SUM(N{fila_ini_mes}:N{fila_fin_mes})")
    ws_1.cell(fila_tot_mes, 15, f"=IF(C{fila_tot_mes}=0,0,N{fila_tot_mes}/C{fila_tot_mes})").number_format = "0.00%"
    ws_1.cell(fila_tot_mes, 16, f"=SUM(P{fila_ini_mes}:P{fila_fin_mes})")
    for c_i in range(1, 17):
        cell = ws_1.cell(fila_tot_mes, c_i)
        cell.border = borde
        cell.fill = fill_total
        cell.font = Font(name="Calibri", size=10, bold=True)

    fila_sep_b2 = fila_tot_mes + 1
    ws_1.row_dimensions[fila_sep_b2].height = 10

    fila_banner_b2 = fila_sep_b2 + 1
    fila_hdr_b2 = fila_banner_b2 + 1
    fila_ini_b2 = fila_hdr_b2 + 1
    fila_fin_b2 = fila_ini_b2 + 2
    fila_tot_b2 = fila_fin_b2 + 1

    estilizar_seccion_banner(ws_1, fila_banner_b2, "2. DESGLOSE POR CATALOGACIÓN DEL MES SELECCIONADO EN B4 (CALIBRACIÓN DE COLORES)", 9)
    headers_1_b2 = [
        "Catalogación", "Cant. Señales", "% del Mes", "Subida Máx. Prom.",
        "Caída DD Prom.", "Tiempo Pico Prom.", "Vol. 1h Prom.", "Señales >= +8%", "Tasa >= +8%"
    ]
    estilizar_fila_headers(ws_1, fila_hdr_b2, headers_1_b2)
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
            cell.border = borde
            cell.font = Font(name="Calibri", size=10)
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
        cell.border = borde
        cell.fill = fill_total
        cell.font = Font(name="Calibri", size=10, bold=True)

    fila_sep_b3 = fila_tot_b2 + 1
    ws_1.row_dimensions[fila_sep_b3].height = 10

    fila_banner_b3 = fila_sep_b3 + 1
    fila_hdr_b3 = fila_banner_b3 + 1
    estilizar_seccion_banner(ws_1, fila_banner_b3, "3. DICTAMEN ASISTENTE IA • QUÉ MONEDAS TIENEN POTENCIAL REAL Y QUÉ DATO DEL GRÁFICO LO CONFIRMA", 16)
    ws_1.merge_cells(start_row=fila_hdr_b3, start_column=4, end_row=fila_hdr_b3, end_column=12)
    ws_1.merge_cells(start_row=fila_hdr_b3, start_column=13, end_row=fila_hdr_b3, end_column=16)
    headers_1_b3 = {
        1: "Moneda",
        2: "Veredicto IA",
        3: "Prob. IA %",
        4: "Dato Gráfico Confirmatorio (1D / 4H / 1H / 15M / OB)",
        13: "Destino Operativo",
    }
    ws_1.row_dimensions[fila_hdr_b3].height = 24
    for col_i in range(1, 17):
        c = ws_1.cell(fila_hdr_b3, col_i, headers_1_b3.get(col_i, None))
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="243B53")
        c.border = borde
        c.alignment = Alignment(horizontal="center", vertical="center")

    top_dictamen = (graduadas_list + activas_list)[:16]
    for idx, item in enumerate(top_dictamen, start=1):
        fila = fila_hdr_b3 + idx
        ws_1.merge_cells(start_row=fila, start_column=4, end_row=fila, end_column=12)
        ws_1.merge_cells(start_row=fila, start_column=13, end_row=fila, end_column=16)
        prob_v = _a_float(item.get("prob_ia"), 50.0)
        if item.get("graduada") or prob_v >= UMBRAL_PROB_GRADUACION:
            veredicto = "✅ CON POTENCIAL (GRADUADA >=90%)"
        elif prob_v >= 75.0:
            veredicto = "🌱 POTENCIAL EN MADURACIÓN"
        else:
            veredicto = "⏳ SIN CONFIRMACIÓN AÚN (VIGILANCIA 30D)"

        dato_graf = (
            f"Est: {item.get('estructura_1d', '1d')} | Fib: {_a_float(item.get('fib_30d'), 0.5):.2f} | "
            f"Comp 4H: {_a_float(item.get('compresion_4h'), 1.0):.2f}x | RSI 1h: {_a_float(item.get('rsi_1h'), 50.0):.1f} | "
            f"Vol 1h: {_a_float(item.get('vol_ratio_1h'), 1.0):.2f}x | OB: {_a_float(item.get('ob_ratio'), 1.0):.2f}x"
        )
        ws_1.cell(fila, 1, item.get("moneda", ""))
        ws_1.cell(fila, 2, veredicto)
        c_prob = ws_1.cell(fila, 3, round(prob_v / 100.0, 3))
        c_prob.number_format = "0.0%"
        ws_1.cell(fila, 4, dato_graf)
        ws_1.cell(fila, 13, item.get("accion_matriz", ""))

        for c_i in range(1, 17):
            cell = ws_1.cell(fila, c_i)
            cell.border = borde
            cell.font = Font(name="Calibri", size=9)
            if idx % 2 == 0:
                cell.fill = fill_zebra

    # --------------------------------------------------------------------------
    # HOJA 2: 2_RADAR_ACTIVO_IA (11 columnas con precios reales y fórmula dinámica)
    # --------------------------------------------------------------------------
    headers_2 = [
        "MONEDA", "ETAPA", "BLINDAJE %", "PRECIO INICIO", "PRECIO ACTUAL",
        "AVANCE SEQ %", "ESTRUCTURA 1D", "VENTANA SIMILITUD", "STOP SUGERIDO %",
        "ACCIÓN MATRIZ", "DICTAMEN ASISTENTE IA"
    ]
    estilizar_cabecera(
        ws_2,
        "ASISTENTE IA • ETAPA 1 CAZADOR TÁCTICO (SEGUIMIENTO 30 DÍAS & GRADUACIÓN >= 90%)",
        f"Diagnóstico Global IA ({ahora_str} ART): Base histórica de {len(registros):,} señales auditadas | Seguimiento obligatorio 30 días | Graduación >= 90% | Stop óptimo: -3.5%.",
        len(headers_2),
    )
    estilizar_fila_headers(ws_2, 4, headers_2)
    ws_2.freeze_panes = "A5"
    ws_2.auto_filter.ref = f"A4:{get_column_letter(len(headers_2))}4"

    combinadas_radar = graduadas_list + activas_list
    for idx, item in enumerate(combinadas_radar, start=1):
        fila = 4 + idx
        mon = item.get("moneda", "")
        etapa_m = _etapa_radar_masculina(item.get("catalogacion", "ROJA"))
        p_ini = _a_float(item.get("precio_inicio"), 0.0)
        p_act = _a_float(precios_vivos.get(mon), default=_a_float(item.get("precio_actual"), p_ini))
        if p_act <= 0 and p_ini > 0:
            p_act = p_ini
        prob_frac = round(_a_float(item.get("prob_ia"), 50.0) / 100.0, 3)

        vals = [
            mon,
            etapa_m,
            prob_frac,
            p_ini,
            p_act,
            f"=IF(D{fila}>0,(E{fila}-D{fila})/D{fila},0)",
            item.get("estructura_1d", "1d"),
            item.get("ventana", "2-4 días"),
            STOP_OPTIMO_CALIBRADO,
            item.get("accion_matriz", ""),
            item.get("dictamen", ""),
        ]
        for c_i, v in enumerate(vals, start=1):
            c = ws_2.cell(fila, c_i, v)
            c.border = borde
            c.font = Font(name="Calibri", size=9)
            if c_i == 2:
                c.fill = fill_roja if etapa_m == "ROJO" else (fill_amar if etapa_m == "AMARILLO" else fill_verd)
                c.alignment = Alignment(horizontal="center")
            elif idx % 2 == 0:
                c.fill = fill_zebra
            if c_i == 3:
                c.number_format = "0.0%"
            elif c_i in (4, 5):
                c.number_format = "0.000000"
            elif c_i in (6, 9):
                c.number_format = "0.00%"

    # --------------------------------------------------------------------------
    # HOJA 4: 4_RANKING_MONEDAS (22 columnas dinámicas vinculadas a B4 y Hoja 3)
    # --------------------------------------------------------------------------
    headers_4 = [
        "N°", "Moneda", "Rep. Históricas", "Rep. Período B4", "Veces VERDE",
        "Veces AMARILLA", "Veces ROJA", "% Verdes", "1ª Aparición", "Última Aparición",
        "Mejor Subida (%)", "Peor Caída DD (%)", "Tiempo Prom. Pico (h)", "Veces Subió 1°",
        "Rebotes >= +8%", "Catalogación Dominante", "Diagnóstico / Prioridad",
        "Recurrencia >= 3 (Ley 1)", "Escalada Color (🟢->🟡->🔴)",
        "Señales Verde Limpias", "Confluencia Pre-Exp", "Pase a Pre-Explosión Verde"
    ]
    estilizar_cabecera(
        ws_4,
        "CAZADOR TÁCTICO • RANKING MAESTRO DE MONEDAS ÚNICAS (ACUMULADO HISTÓRICO)",
        "Métricas 100% dinámicas vinculadas a '3_REGISTRO_MAESTRO' y al período seleccionado en '1_RESUMEN_MENSUAL_IA'!B4.",
        len(headers_4),
    )
    estilizar_fila_headers(ws_4, 4, headers_4)
    ws_4.freeze_panes = "A5"
    ws_4.auto_filter.ref = f"A4:{get_column_letter(len(headers_4))}4"

    por_mon = defaultdict(list)
    for r in registros:
        por_mon[r["moneda"]].append(r)

    monedas_ordenadas = sorted(
        por_mon.items(),
        key=lambda kv: (-len(kv[1]), -max(_a_float(x.get("max_subida")) for x in kv[1]), kv[0]),
    )
    for idx, (mon, items) in enumerate(monedas_ordenadas, start=1):
        fila = 4 + idx
        fechas = sorted(x["fecha"] for x in items if x.get("fecha"))
        primera_f = fechas[0] if fechas else ""
        ultima_f = fechas[-1] if fechas else ""
        mejor_sub = max(_a_float(x.get("max_subida")) for x in items)
        peor_dd = min(_a_float(x.get("max_dd")) for x in items)

        ws_4.cell(fila, 1, f"=IF(B{fila}=\"\",\"\",ROW()-4)")
        ws_4.cell(fila, 2, mon)
        ws_4.cell(fila, 3, f"=IF(B{fila}=\"\",\"\",COUNTIF('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila}))")
        ws_4.cell(fila, 4, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$C$5:$C${max_ref_row},'1_RESUMEN_MENSUAL_IA'!$B$4))")
        ws_4.cell(fila, 5, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\"))")
        ws_4.cell(fila, 6, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"AMARILLA\"))")
        ws_4.cell(fila, 7, f"=IF(B{fila}=\"\",\"\",COUNTIFS('3_REGISTRO_MAESTRO'!$F$5:$F${max_ref_row},B{fila},'3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"ROJA\"))")
        ws_4.cell(fila, 8, f"=IF(OR(B{fila}=\"\",C{fila}=0),\"\",E{fila}/C{fila})").number_format = "0.00%"
        ws_4.cell(fila, 9, primera_f)
        ws_4.cell(fila, 10, ultima_f)
        ws_4.cell(fila, 11, round(mejor_sub, 4)).number_format = "0.00%"
        ws_4.cell(fila, 12, round(peor_dd, 4)).number_format = "0.00%"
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
            cell.border = borde
            cell.font = Font(name="Calibri", size=9)
            if idx % 2 == 0:
                cell.fill = fill_zebra

    # --------------------------------------------------------------------------
    # HOJA 5: 5_AUDITORIA_SETUPS (TABLA 1 Y TABLA 2 100% REALES)
    # --------------------------------------------------------------------------
    estilizar_cabecera(
        ws_5,
        "AUDITORÍA ESTADÍSTICA POR ETAPA, ESTRUCTURA 1D Y RESULTADO REAL • CAZADOR TÁCTICO",
        f"Métricas 100% reales y dinámicas calculadas directamente sobre las {len(registros):,} señales de '3_REGISTRO_MAESTRO' (sin valores fijos).",
        8,
    )
    ws_5.freeze_panes = "A6"

    estilizar_seccion_banner(ws_5, 4, f"1. RENDIMIENTO REAL POR ETAPA & ESTRUCTURA 1D (BASE AUDITADA: {len(registros):,} SEÑALES)", 7)
    headers_5_t1 = [
        "SEGMENTO / SETUP", "SEÑALES TOTALES", "REBOTES >=6%", "EFECTIVIDAD %",
        "MÁX SUBIDA PROM %", "DD PREVIO PROM %", "STOP ÓPTIMO CALIBRADO %"
    ]
    estilizar_fila_headers(ws_5, 5, headers_5_t1)
    for idx, (seg_lbl, col_crit, val_crit, stp_cal) in enumerate(SEGMENTOS_AUDITORIA_TABLA1, start=1):
        fila = 5 + idx
        rng_crit = f"'3_REGISTRO_MAESTRO'!${col_crit}$5:${col_crit}${max_ref_row}"
        ws_5.cell(fila, 1, seg_lbl)
        ws_5.cell(fila, 2, f"=COUNTIF({rng_crit},\"{val_crit}\")")
        ws_5.cell(fila, 3, f"=COUNTIFS({rng_crit},\"{val_crit}\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.06\")")
        ws_5.cell(fila, 4, f"=IF(B{fila}=0,0,C{fila}/B{fila})").number_format = "0.00%"
        ws_5.cell(fila, 5, f"=IFERROR(AVERAGEIF({rng_crit},\"{val_crit}\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row}),0)").number_format = "0.00%"
        ws_5.cell(fila, 6, f"=IFERROR(AVERAGEIF({rng_crit},\"{val_crit}\",'3_REGISTRO_MAESTRO'!$P$5:$P${max_ref_row}),0)").number_format = "0.00%"
        ws_5.cell(fila, 7, stp_cal).number_format = "0.00%"
        for c_i in range(1, 8):
            cell = ws_5.cell(fila, c_i)
            cell.border = borde
            cell.font = Font(name="Calibri", size=10)
            if idx % 2 == 0:
                cell.fill = fill_zebra

    ws_5.row_dimensions[13].height = 10

    estilizar_seccion_banner(ws_5, 14, f"2. DISTRIBUCIÓN DINÁMICA POR RESULTADO AUDITADO (SOBRE TOTAL UNIFICADO DE {len(registros):,} SEÑALES)", 8)
    headers_5_t2 = [
        "RESULTADO REAL AUDITADO", "CANT. SEÑALES", "% DEL TOTAL", "VERDES",
        "AMARILLAS", "ROJAS", "SUBIDA MÁX. PROM.", "CAÍDA DD PROM."
    ]
    estilizar_fila_headers(ws_5, 15, headers_5_t2)

    resultados_presentes = sorted({str(r.get("resultado") or "").strip() for r in registros if str(r.get("resultado") or "").strip()})
    lista_estados_t2 = list(ESTADOS_AUDITORIA_TABLA2)
    for est in resultados_presentes:
        if est not in lista_estados_t2:
            lista_estados_t2.append(est)

    fila_tot_t2 = 16 + len(lista_estados_t2)
    for idx, estado_lbl in enumerate(lista_estados_t2):
        fila = 16 + idx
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
            cell.border = borde
            cell.font = Font(name="Calibri", size=9)
            if idx % 2 == 1:
                cell.fill = fill_zebra

    ws_5.cell(fila_tot_t2, 1, "TOTAL SEÑALES AUDITADAS")
    ws_5.cell(fila_tot_t2, 2, f"=SUM(B16:B{fila_tot_t2 - 1})")
    ws_5.cell(fila_tot_t2, 3, f"=SUM(C16:C{fila_tot_t2 - 1})").number_format = "0.00%"
    ws_5.cell(fila_tot_t2, 4, f"=SUM(D16:D{fila_tot_t2 - 1})")
    ws_5.cell(fila_tot_t2, 5, f"=SUM(E16:E{fila_tot_t2 - 1})")
    ws_5.cell(fila_tot_t2, 6, f"=SUM(F16:F{fila_tot_t2 - 1})")
    ws_5.cell(fila_tot_t2, 7, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row}),0)").number_format = "0.00%"
    ws_5.cell(fila_tot_t2, 8, f"=IFERROR(AVERAGE('3_REGISTRO_MAESTRO'!$P$5:$P${max_ref_row}),0)").number_format = "0.00%"
    for c_i in range(1, 9):
        cell = ws_5.cell(fila_tot_t2, c_i)
        cell.border = borde
        cell.fill = fill_total
        cell.font = Font(name="Calibri", size=10, bold=True)

    # --------------------------------------------------------------------------
    # HOJA 6: 6_FILTRO_POTENCIAL_VERDE (EMBUDO 100% EXCLUYENTE SIN SOLAPAMIENTO)
    # --------------------------------------------------------------------------
    headers_6 = [
        "ETAPA DEL EMBUDO EXCLUYENTE", "SEÑALES", "% DEL UNIVERSO",
        "REBOTE >= +8% (REAL)", "BENCHMARK AUDITORÍA", "DESTINO OPERATIVO"
    ]
    estilizar_cabecera(
        ws_6,
        "CAZADOR TÁCTICO • EMBUDO EXCLUYENTE 6 LEYES & GRADUACIÓN A PRE-EXPLOSIÓN (>= 90%)",
        "Partición matemática exacta (100,0%): cada señal VERDE cae en exactamente una etapa excluyente de limpieza hasta graduarse (>=90%).",
        len(headers_6),
    )
    estilizar_fila_headers(ws_6, 4, headers_6)
    ws_6.freeze_panes = "A5"
    ws_6.auto_filter.ref = f"A4:{get_column_letter(len(headers_6))}4"

    # Partición estricta sobre columna AH (entrega_pre_exp), AF (escalada) y AI (confluencia):
    # - Paso 1: AH = "DESCARTADA_MALEZA"
    # - Paso 2: AH = "RETENER_EN_CAZADOR" y AF = "NO (SOLO VERDE)" y AI = "NO"
    # - Paso 3: AH = "RETENER_EN_CAZADOR" y AF = "NO (SOLO VERDE)" y AI <> "NO"
    # - Paso 4: AH = "RETENER_EN_CAZADOR" y AF <> "NO (SOLO VERDE)"
    # - Paso 5: AH = "APROBADA_A_PRE_EXPLOSION"
    # Nota: Como `enriquecer_6_leyes_y_auditar` asigna exactamente uno de esos 3 valores a AH,
    # los 5 pasos forman una partición matemática exacta del universo VERDE (100.00%).
    embudo_defs = [
        (
            "1. VERDE TOTAL (Universo Bruto 100%)",
            f"=COUNTIF('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\")",
            f"=IF(B5=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B5)",
            0.432,
            "Universo bruto detectado en Verde (Base 100%)",
        ),
        (
            "2. PASO 1 • DESCARTADA_MALEZA (Caída / Falso Verde)",
            f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"DESCARTADA_MALEZA\")",
            f"=IF(B6=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"DESCARTADA_MALEZA\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B6)",
            0.065,
            "Bloqueada de raíz por Filtro Ley 1 (Vigilancia 30d)",
        ),
        (
            "3. PASO 2 • RETENER (Sin Escalada ni Confluencia)",
            f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"NO\")",
            f"=IF(B7=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"NO\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B7)",
            0.206,
            "En espera de recurrencia o confirmación (30d)",
        ),
        (
            "4. PASO 3 • CONFLUENCIA PRE-EXP (Sin Escalada Color aún)",
            f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"<>NO\")",
            f"=IF(B8=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_ref_row},\"<>NO\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B8)",
            0.655,
            "Detectada en ambos radares; aguarda escalada >=90%",
        ),
        (
            "5. PASO 4 • ESCALADA EN CURSO (🟢->🟡 o Rep<3)",
            f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"<>NO (SOLO VERDE)\")",
            f"=IF(B9=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_ref_row},\"<>NO (SOLO VERDE)\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B9)",
            0.672,
            "Momentum iniciado; falta completar Rojo >=90%",
        ),
        (
            "6. PASO 5 • GRADUADA A PRE-EXPLOSIÓN VERDE (Prob >= 90%)",
            f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"APROBADA_A_PRE_EXPLOSION\")",
            f"=IF(B10=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_ref_row},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_ref_row},\"APROBADA_A_PRE_EXPLOSION\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_ref_row},\">=0.08\")/B10)",
            0.698,
            "Filtro Elite Final (>=90%): Pasa a Verde Pre-Explosión",
        ),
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
            cell = ws_6.cell(fila, c_i)
            cell.border = borde
            cell.font = Font(name="Calibri", size=10)

    ws_6.cell(11, 1, "TOTAL CONTROL EMBUDO EXCLUYENTE (Pasos 2 a 6)")
    ws_6.cell(11, 2, "=SUM(B6:B10)")
    ws_6.cell(11, 3, "=SUM(C6:C10)").number_format = "0.00%"
    ws_6.cell(11, 4, "=D5").number_format = "0.00%"
    ws_6.cell(11, 5, 0.432).number_format = "0.00%"
    ws_6.cell(11, 6, "Verificación matemática exacta (Suma = 100,0%)")
    for c_i in range(1, 7):
        cell = ws_6.cell(11, c_i)
        cell.border = borde
        cell.fill = fill_total
        cell.font = Font(name="Calibri", size=10, bold=True)

    # --------------------------------------------------------------------------
    # HOJA 7: 7_SEGUIMIENTO_GRADUADAS_30D (14 columnas con datos reales y fórmulas)
    # --------------------------------------------------------------------------
    headers_7 = [
        "N°", "Moneda", "Fecha 1ª Detección", "Precio Detección ($)",
        "Fecha Graduación (>=90%)", "Precio Graduación ($)", "Prob. IA (%)",
        "¿Pasó por los 3 Colores?", "¿Pasó por Pre-Explosión?",
        "Precio Máx. Alcanzado ($)", "Máx. Subida desde Detec. (%)",
        "Tiempo Radar -> Ganadora (h)", "Tiempo Radar -> Ganadora (d)",
        "Estado Objetivo (Seguimiento 30d)"
    ]
    gan_logradas = sum(
        1 for g in graduadas_list
        if (
            ((max(_a_float(g.get("precio_max")), _a_float(precios_vivos.get(g.get("moneda", "")))) - _a_float(g.get("precio_inicio"))) / _a_float(g.get("precio_inicio")))
            if _a_float(g.get("precio_inicio")) > 0 else _a_float(g.get("max_subida_det"))
        ) >= OBJETIVO_GANADORA_PCT
    )
    tasa_conv = (gan_logradas / len(graduadas_list) * 100.0) if graduadas_list else 0.0
    estilizar_cabecera(
        ws_7,
        "CAZADOR TÁCTICO • SEGUIMIENTO ACUMULATIVO DE MONEDAS GRADUADAS A PRE-EXPLOSIÓN (OBJETIVO GANADORAS)",
        f"Registro histórico y en vivo de monedas graduadas desde Rojo Cazador (>=90%) a Pre-Explosión Verde: {len(graduadas_list)} graduadas | {gan_logradas} objetivos logrados (>=+10%) | Tasa de conversión: {tasa_conv:.1f}%.",
        len(headers_7),
    )
    estilizar_fila_headers(ws_7, 4, headers_7)
    ws_7.freeze_panes = "A5"
    ws_7.auto_filter.ref = f"A4:{get_column_letter(len(headers_7))}4"

    for idx, g in enumerate(graduadas_list, start=1):
        fila = 4 + idx
        mon = g.get("moneda", "")
        p_det = _a_float(g.get("precio_inicio"), 0.0)
        p_grad = _a_float(g.get("precio_graduacion"), default=p_det)
        p_vivo = _a_float(precios_vivos.get(mon), default=_a_float(g.get("precio_actual"), p_grad))
        p_max = max(_a_float(g.get("precio_max"), default=p_grad), p_grad, p_vivo, p_det)
        max_sub_det = round((p_max - p_det) / p_det, 4) if p_det > 0 else _a_float(g.get("max_subida_det"), 0.0)
        prob_frac = round(_a_float(g.get("prob_ia"), 91.0) / 100.0, 3)

        if max_sub_det >= OBJETIVO_GANADORA_PCT:
            estado_30d = f"🏆 OBJETIVO LOGRADO (+{max_sub_det*100:.1f}% >= +10%)"
        elif max_sub_det >= UMBRAL_REBOTE_PCT:
            estado_30d = f"✅ REBOTE EXITOSO (+{max_sub_det*100:.1f}% >= +8%)"
        else:
            dias_g = min(int(_a_float(g.get("dias_radar"), 0)), DIAS_SEGUIMIENTO_OBLIGATORIO)
            estado_30d = f"⏳ EN SEGUIMIENTO 30D (Día {dias_g}/30 • +{max_sub_det*100:.1f}%)"

        vals_7 = [
            idx,
            mon,
            g.get("fecha_inicio", ""),
            p_det,
            g.get("fecha_graduacion", ""),
            p_grad,
            prob_frac,
            g.get("escalada", "PARCIAL (🔴)"),
            g.get("paso_pre_exp", "SÍ (Verde Etapa 2)"),
            p_max,
            f"=IF(D{fila}>0,(J{fila}-D{fila})/D{fila},0)",
            _a_float(g.get("tiempo_pico_h"), 0.0),
            f"=ROUND(L{fila}/24,1)",
            estado_30d,
        ]
        for c_i, v in enumerate(vals_7, start=1):
            c = ws_7.cell(fila, c_i, v)
            c.border = borde
            c.font = Font(name="Calibri", size=9)
            if idx % 2 == 0:
                c.fill = fill_zebra
            if c_i in (4, 6, 10):
                c.number_format = "0.000000"
            elif c_i == 7:
                c.number_format = "0.0%"
            elif c_i == 11:
                c.number_format = "0.00%"
            elif c_i in (12, 13):
                c.number_format = "0.0"

    for ws in wb.worksheets:
        for col_idx in range(1, ws.max_column + 1):
            col_ltr = get_column_letter(col_idx)
            max_len = len(str(ws.cell(4, col_idx).value or ""))
            for r_i in range(5, min(ws.max_row + 1, 160)):
                txt = str(ws.cell(r_i, col_idx).value or "")
                if not txt.startswith("="):
                    max_len = max(max_len, len(txt))
            ws.column_dimensions[col_ltr].width = min(max(max_len + 4, 12), 46)

    tmp_out = ruta_xlsx + ".building.xlsx"
    wb.save(tmp_out)
    inyectar_cache_formulas_xlsx(tmp_out)
    shutil.move(tmp_out, ruta_xlsx)


def limpiar_archivos_excel_heredados():
    """Elimina cualquier copia Excel paralela previa para que exista un único Excel."""
    for ruta_vieja in ARCHIVOS_EXCEL_HEREDADOS:
        if os.path.exists(ruta_vieja):
            try:
                os.remove(ruta_vieja)
            except Exception:
                pass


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
        ax.set_title(f"Cazador Táctico {VERSION_BOT} • Top Candidatas por Probabilidad IA")
        ax.grid(axis="x", linestyle="--", alpha=0.4)
        for i, v in enumerate(probs):
            ax.text(v + 1.0, i, f"{v:.1f}%", va="center", fontsize=8.5, fontweight="bold")
        plt.tight_layout()
        plt.savefig(ruta_png)
        plt.close(fig)
        return ruta_png
    except Exception:
        return None


def generar_dictamen_gemini(top_candidatas: list, btc_ctx: str) -> str:
    """Genera una síntesis táctica breve vía Gemini API (SDK google-genai con fallback REST)."""
    if not GEMINI_API_KEY or not top_candidatas:
        return ""
    resumen_cands = "\n".join(
        f"- {c['moneda']}: Prob {c['prob_ia']}%, Etapa {c['etapa_blindaje']}, Est1D={c['estructura_1d']}, "
        f"RSI1h={c['rsi_1h']}, Vol1h={c['vol_ratio_1h']}x, OB={c['ob_ratio']}x, Motivo={c['motivo']}"
        for c in top_candidatas[:6]
    )
    prompt = (
        f"Eres el analista cuantitativo de Cazador Táctico Spot (stop -3.5%, objetivo +10%). "
        f"Contexto BTC actual: {btc_ctx}.\nCandidatas principales:\n{resumen_cands}\n"
        f"Escribe exactamente 2 líneas breves en español con el sesgo táctico y qué vigilar en soporte/liquidez."
    )
    try:
        from google import genai
        client = genai.Client(api_key=GEMINI_API_KEY)
        resp = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=prompt,
        )
        if resp and resp.text:
            return resp.text.strip()[:420]
    except Exception:
        pass

    for modelo in ("gemini-2.5-flash", "gemini-2.0-flash"):
        try:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/{modelo}:generateContent?key={GEMINI_API_KEY}"
            resp = HTTP_SESSION.post(
                url,
                json={"contents": [{"parts": [{"text": prompt}]}]},
                timeout=12,
            )
            if resp.status_code == 200:
                data = resp.json()
                txt = (
                    data.get("candidates", [{}])[0]
                    .get("content", {})
                    .get("parts", [{}])[0]
                    .get("text", "")
                    .strip()
                )
                if txt:
                    return txt[:420]
        except Exception:
            continue
    return ""


# ==============================================================================
# ENVÍO A TELEGRAM (TEXTO + GRÁFICO + EXCEL ÚNICO EN HILO 4)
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
                resp = HTTP_SESSION.post(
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
                    HTTP_SESSION.post(
                        f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage",
                        data=payload,
                        timeout=15,
                    )
        else:
            for i in range(0, len(texto), 3800):
                payload = dict(base_params)
                payload["text"] = texto[i:i + 3800]
                resp = HTTP_SESSION.post(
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
                resp_doc = HTTP_SESSION.post(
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
# FLUJO PRINCIPAL ETAPA 1 UNIFICADO (LIBRO ÚNICO DEFINITIVO)
# ==============================================================================
def main():
    ahora = ahora_art()
    fecha_hoy = ahora.strftime("%Y-%m-%d")
    periodo_hoy = ahora.strftime("%Y-%m")
    mes_hoy = MESES_ES.get(ahora.strftime("%m"), ahora.strftime("%B"))
    hora_hoy = ahora.strftime("%H:%M")
    ahora_str = ahora.strftime("%Y-%m-%d %H:%M")

    btc_ctx = obtener_contexto_btc()
    tickers_24hr = binance_get("/api/v3/ticker/24hr")
    precios_vivos = obtener_mapa_precios_spot(tickers_24hr)

    historial_perlas = cargar_y_blindar_historial_perlas(fecha_hoy)
    activas = historial_perlas["activas"]
    graduadas = historial_perlas["graduadas"]

    grad_excel = importar_graduadas_desde_excel_unico(fecha_hoy)
    for mon, g_item in grad_excel.items():
        if mon not in graduadas:
            graduadas[mon] = g_item
            activas.pop(mon, None)

    act_excel = importar_activas_desde_excel_unico(fecha_hoy)
    for mon, a_item in act_excel.items():
        if mon not in activas and mon not in graduadas:
            activas[mon] = a_item

    ganadoras_raw = cargar_json(ARCHIVO_HISTORIAL_GANADORAS, {"ganadoras": []})

    registros_prev = cargar_registros_maestros(
        historial_perlas=historial_perlas,
        ganadoras_raw=ganadoras_raw,
        fecha_default=fecha_hoy,
    )
    stats_por_moneda = defaultdict(lambda: {"dias": set(), "wins": 0})
    for r in registros_prev:
        m = r["moneda"]
        if r.get("fecha"):
            stats_por_moneda[m]["dias"].add(r["fecha"])
        if _a_float(r.get("max_subida")) >= UMBRAL_REBOTE_PCT:
            stats_por_moneda[m]["wins"] += 1

    universo = escanear_universo_3_bandas(tickers_24hr)
    for u in universo:
        if u.get("moneda") and _a_float(u.get("precio")) > 0:
            precios_vivos[u["moneda"]] = _a_float(u["precio"])

    mtf_por_moneda = analizar_universo_paralelo(universo, max_workers=8)

    nuevos_registros = []
    for cand in universo:
        mon = cand["moneda"]
        precio = _a_float(cand["precio"])
        mtf = mtf_por_moneda.get(mon)
        if not mtf:
            continue

        st_raw = stats_por_moneda[mon]
        st = {"rep": len(st_raw["dias"]) + (0 if fecha_hoy in st_raw["dias"] else 1), "wins": st_raw["wins"]}
        eval_res = evaluar_probabilidad_y_etapa(cand, mtf, st)
        prob_ia = eval_res["prob_ia"]
        cat = eval_res["catalogacion"]
        etapa_blindaje = eval_res["etapa_blindaje"]
        graduada_ahora = eval_res["graduada"]

        ya_estaba_graduada = mon in graduadas
        prev_item = graduadas.get(mon) or activas.get(mon) or {}
        es_graduada_final = graduada_ahora or ya_estaba_graduada

        p_ini = _a_float(prev_item.get("precio_inicio"), default=precio)
        if p_ini <= 0:
            p_ini = precio
        p_max = max(_a_float(prev_item.get("precio_max"), default=precio), precio)
        try:
            f_ini_dt = datetime.strptime(str(prev_item.get("fecha_inicio") or fecha_hoy)[:10], "%Y-%m-%d").replace(tzinfo=TZ_ART)
            dias_radar = max((ahora.date() - f_ini_dt.date()).days, 0)
        except Exception:
            dias_radar = int(_a_float(prev_item.get("dias_radar"), default=0))

        etapas_vistas = list(prev_item.get("etapas_vistas") or [])
        if cat not in etapas_vistas:
            etapas_vistas.append(cat)

        prob_efectiva = max(prob_ia, _a_float(prev_item.get("prob_ia"), 0.0)) if ya_estaba_graduada else prob_ia

        accion_txt = (
            "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN) | ROJO_DISPARO_INMEDIATO"
            if es_graduada_final
            else (
                "SEGUIMIENTO_SEMANAL | ROJO_FILTRO_90" if cat == "ROJA"
                else ("SEGUIMIENTO_SEMANAL | AMARILLO_MADURACION" if cat == "AMARILLA" else "SEGUIMIENTO_SEMANAL | VERDE_SIEMBRA")
            )
        )
        dictamen_txt = (
            f"🛡️ Graduada a Pre-Explosión Verde (3⭐⭐⭐ ROJO CERTIFICADO • Prob {prob_efectiva:.1f}% >= 90% • Día {dias_radar}/30)"
            if es_graduada_final
            else f"⏳ {_etapa_radar_masculina(cat).title()} en Limpieza ({etapa_blindaje} • Prob {prob_ia:.1f}% < 90% • Día {dias_radar}/30)"
        )

        ficha = {
            "moneda": mon,
            "fecha_inicio": str(prev_item.get("fecha_inicio") or fecha_hoy)[:10],
            "fecha_graduacion": str(prev_item.get("fecha_graduacion") or (fecha_hoy if es_graduada_final else ""))[:10],
            "precio_inicio": p_ini,
            "precio_graduacion": _a_float(prev_item.get("precio_graduacion"), default=(precio if es_graduada_final else p_ini)),
            "precio_actual": precio,
            "precio_max": p_max,
            "dias_radar": dias_radar,
            "prob_ia": prob_efectiva,
            "catalogacion": "ROJA" if es_graduada_final else cat,
            "etapa_blindaje": "3⭐⭐⭐ ROJO CERTIFICADO" if es_graduada_final else etapa_blindaje,
            "estructura_1d": mtf["estructura_1d"],
            "fib_30d": mtf["fib_30d"],
            "compresion_4h": mtf["compresion_4h"],
            "rsi_1h": mtf["rsi_1h"],
            "vol_ratio_1h": mtf["vol_ratio_1h"],
            "ob_ratio": mtf["ob_ratio"],
            "ventana": eval_res["ventana_corta"],
            "graduada": es_graduada_final,
            "avance_seq": round((precio - p_ini) / p_ini, 6) if p_ini > 0 else 0.0,
            "accion_matriz": accion_txt,
            "dictamen": dictamen_txt,
            "etapas_vistas": etapas_vistas,
            "motivo": eval_res["motivo"],
        }

        if es_graduada_final:
            graduadas[mon] = ficha
            activas.pop(mon, None)
        else:
            activas[mon] = ficha

        if cat in ("ROJA", "AMARILLA") or prob_ia >= 62.0:
            cat_reg = "ROJA" if es_graduada_final else cat
            etp_reg = "3⭐⭐⭐ ROJO CERTIFICADO" if es_graduada_final else etapa_blindaje
            nuevos_registros.append(_construir_registro_base(
                fecha=fecha_hoy,
                periodo=periodo_hoy,
                nombre_mes=f"{periodo_hoy} • {mes_hoy}",
                hora=hora_hoy,
                moneda=mon,
                catalogacion=cat_reg,
                etapa_blindaje=etp_reg,
                precio_ini=precio,
                var_24h=_a_float(cand.get("chg_24h")),
                vol_1h=mtf["vol_ratio_1h"],
                taker_buy=mtf["taker_buy_pct"],
                btc_ctx=btc_ctx,
                precio_max=precio,
                max_subida=0.0,
                max_dd=0.0,
                tiempo_pico_h=0.0,
                orden_mov=mtf["gatillo_15m"],
                ret_24h=None,
                ret_48h=None,
                estructura_1d=mtf["estructura_1d"],
                fib=mtf["fib_30d"],
                rsi_1h=mtf["rsi_1h"],
                resultado="EN_SEGUIMIENTO_30D (Día 0/30)",
                paso_pre_exp="SÍ (Pre-Exp)" if es_graduada_final else "NO",
                operada="NO",
                origen=f"Cazador {VERSION_BOT}",
                filtro_caida="OK",
                filtro_falso_verde="NO_FALSO_VERDE",
                recurrencia=st["rep"],
                rec_ley1="SI (>=3)" if st["rep"] >= 3 else "NO (<3)",
                escalada="PARCIAL (🔴)" if cat_reg == "ROJA" else "NO (SOLO VERDE)",
                clasif_verde="POTENCIAL_SUBIDA (ALTA >=90%)" if es_graduada_final else "POTENCIAL_SUBIDA (MEDIO)",
                entrega_pre_exp="APROBADA_A_PRE_EXPLOSION" if es_graduada_final else "RETENER_EN_CAZADOR",
                confluencia="SÍ (65.5%)" if es_graduada_final else "NO",
                motivo_6_leyes=eval_res["motivo"],
                ventana_subida=eval_res["ventana_corta"],
            ))

    todos_registros = deduplicar_registros(registros_prev + nuevos_registros)
    todos_registros = completar_precios_historicos_cero(todos_registros)
    todos_registros = enriquecer_6_leyes_y_auditar(todos_registros, precios_vivos, ahora, graduadas)

    actualizar_fichas_seguimiento_global(activas, graduadas, precios_vivos, ahora)
    hidratar_fichas_desde_registros_maestros(activas, graduadas, todos_registros, precios_vivos, ahora)

    activas_list = sorted(activas.values(), key=lambda x: _a_float(x.get("prob_ia")), reverse=True)
    graduadas_list = sorted(graduadas.values(), key=lambda x: _a_float(x.get("prob_ia")), reverse=True)

    historial_perlas["ultima_actualizacion"] = ahora_str
    historial_perlas["activas"] = {x["moneda"]: x for x in activas_list}
    historial_perlas["graduadas"] = {x["moneda"]: x for x in graduadas_list}
    guardar_json(ARCHIVO_HISTORIAL_PERLAS, historial_perlas)

    ganadoras_unificadas = consolidar_ganadoras_unificadas(ganadoras_raw, todos_registros)
    guardar_json(ARCHIVO_HISTORIAL_GANADORAS, ganadoras_unificadas)

    construir_workbook_7_hojas(
        ARCHIVO_EXCEL_UNICO,
        todos_registros,
        activas_list,
        graduadas_list,
        precios_vivos,
        btc_ctx,
        ahora_str,
        periodo_hoy,
    )
    limpiar_archivos_excel_heredados()

    prioridad_etapa2 = graduadas_list[:15]
    seguimiento_semanal = [x for x in activas_list if _a_float(x.get("prob_ia")) >= 65.0][:20]
    top_oportunidades = (graduadas_list + activas_list)[:12]
    sintesis_gemini = generar_dictamen_gemini(top_oportunidades, btc_ctx)

    reporte_ia = {
        "version": VERSION_BOT,
        "generado_art": ahora_str,
        "btc_contexto": btc_ctx,
        "sintesis_ia": sintesis_gemini,
        "total_registros": len(todos_registros),
        "total_activas": len(activas_list),
        "total_graduadas": len(graduadas_list),
        "total_ganadoras_hist": len(ganadoras_unificadas["ganadoras"]),
        "prioridad_etapa2": prioridad_etapa2,
        "seguimiento_semanal": seguimiento_semanal,
        "top_oportunidades": top_oportunidades,
    }
    guardar_json(ARCHIVO_REPORTE_JSON, reporte_ia)

    img_path = generar_grafico_resumen(activas_list, graduadas_list)
    lineas_msg = [
        f"🎯 CAZADOR TÁCTICO {VERSION_BOT} UNIFICADO • {ahora_str} ART",
        f"BTC: {btc_ctx} | Histórico: {len(todos_registros):,} | Activas: {len(activas_list)} | Graduadas (>=90%): {len(graduadas_list)} | Ganadoras: {len(ganadoras_unificadas['ganadoras'])}",
    ]
    if sintesis_gemini:
        lineas_msg.append(f"🧠 IA: {sintesis_gemini}")
    if graduadas_list:
        g_txt = ", ".join(f"{g['moneda']} ({_a_float(g['prob_ia']):.1f}%)" for g in graduadas_list[:8])
        lineas_msg.append(f"🛡️ Graduadas Etapa 2: {g_txt}")
    if seguimiento_semanal:
        lineas_msg.append("⏳ Seguimiento / Limpieza:")
        for i, s in enumerate(seguimiento_semanal[:8], start=1):
            p_act = _a_float(precios_vivos.get(s["moneda"]), default=_a_float(s.get("precio_actual")))
            lineas_msg.append(
                f"  {i}. {s['moneda']} | {_a_float(s['prob_ia']):.1f}% | ${p_act:g} | {s.get('ventana', '')} | {s.get('motivo', '')}"
            )

    caption_doc = (
        f"📊 Excel Único Cazador Táctico 7 Hojas ({fecha_hoy}): "
        f"{len(todos_registros):,} señales auditadas | Graduadas >=90%: {len(graduadas_list)} monedas."
    )
    enviar_telegram(
        "\n".join(lineas_msg),
        ruta_imagen=img_path,
        ruta_excel=ARCHIVO_EXCEL_UNICO,
        caption_excel=caption_doc,
    )
    if img_path and os.path.exists(img_path):
        try:
            os.remove(img_path)
        except Exception:
            pass


if __name__ == "__main__":
    main()
