#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA • CADENA ASISTENTE + JEFE -> TRADER
- Cadena estricta: lee SOLO Matriz Central y Bot Pre-Explosión (pre-gatillo y/o comprimidas).
- Espejo Binance: consulta cotización en vivo SOLO de monedas habilitadas y posiciones abiertas.
- Regla de Subida y Salida:
  * SIN techo de subida (acompaña toda la onda alcista).
  * Tolerancia 0 a pérdida (breakeven rápido) y pérdida máxima absoluta <= 1.0%.
  * Gatillo de salida: al tocar un máximo, si retrocede 0.30% y no continúa subiendo, cierra al instante.
Versión: BETA-7.2-SIN-TECHO-SUBIDA-SALIDA-PICO
"""

import os
import re
import sys
import csv
import json
import glob
import time
import uuid
import math
import subprocess
from datetime import datetime, timezone, timedelta

for mod, pkg in [("requests", "requests"), ("openpyxl", "openpyxl")]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TZ_ART = timezone(timedelta(hours=-3))
VERSION_BOT = "BETA-7.2-SIN-TECHO-SUBIDA-SALIDA-PICO"

ARCHIVO_SALIDA_TRADER = (
    os.getenv("ARCHIVO_SALIDA_TRADER") or "estado_trader_ia_autonomo.json"
).strip()

ARCHIVO_REPORTE_TXT = (
    os.getenv("ARCHIVO_REPORTE_TXT") or "reporte_trader_ia_autonomo.txt"
).strip()

ARCHIVO_EXCEL_REGISTRO = (
    os.getenv("ARCHIVO_EXCEL_REGISTRO")
    or os.getenv("ARCHIVO_EXCEL_TRADER")
    or "TRADER_IA_AUTONOMO_BETA.xlsx"
).strip()

ARCHIVO_CSV_BITACORA = (
    os.getenv("ARCHIVO_CSV_BITACORA") or "bitacora_trader_ia_autonomo.csv"
).strip()

MATRIZ_CENTRAL_FUENTES = [
    p.strip()
    for p in (
        os.getenv("MATRIZ_CENTRAL_FUENTES")
        or "estado_matriz_central.json,cerebro_matriz_central.json,pase_trader_ia.json"
    ).split(",")
    if p.strip()
]

PRE_EXPLOSION_FUENTES = [
    p.strip()
    for p in (
        os.getenv("PRE_EXPLOSION_FUENTES")
        or "reporte_ia_pre_explosion.json,estado_pre_explosion.json"
    ).split(",")
    if p.strip()
]

EXIGIR_PREGATILLO_O_COMPRIMIDA = (
    os.getenv("EXIGIR_PREGATILLO_O_COMPRIMIDA") or "1"
).strip().lower() in {"1", "true", "yes", "si"}

BINANCE_BASE_URLS = [
    "https://api.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://data-api.binance.vision",
]

TELEGRAM_BOT_TOKEN = (
    os.getenv("TELEGRAM_BOT_TOKEN")
    or os.getenv("TELEGRAM_TOKEN_TRADER")
    or ""
).strip()
TELEGRAM_CHAT_ID = (
    os.getenv("TELEGRAM_CHAT_ID")
    or os.getenv("TELEGRAM_CHAT_ID_TRADER")
    or ""
).strip()
TELEGRAM_TOPIC_ID = (os.getenv("TELEGRAM_TOPIC_ID") or "").strip()
ENVIAR_TELEGRAM_CADA_CICLO = (
    os.getenv("ENVIAR_TELEGRAM_CADA_CICLO") or "0"
).strip().lower() in {"1", "true", "yes", "si"}
ENVIAR_EXCEL_TELEGRAM = (
    os.getenv("ENVIAR_EXCEL_TELEGRAM") or "1"
).strip().lower() in {"1", "true", "yes", "si"}

_poll_env = os.getenv("POLL_VIVO_SEGUNDOS") or os.getenv("SEGUNDOS_POLL_VIVO") or "5.0"
POLL_VIVO_SEGUNDOS = max(2.0, float(_poll_env))
INTERVALO_REPORTE_MIN = max(1.0, float(os.getenv("INTERVALO_REPORTE_MIN") or 10.0))
INTERVALO_EXCEL_MIN = max(1.0, float(os.getenv("INTERVALO_EXCEL_MIN") or 15.0))

# Reglas estrictas de pérdida y salida desde máximo:
# - Tolerancia 0 a pérdida en cuanto despega (+0.35% activa piso +0.15%)
# - Pérdida máxima absoluta nunca superior al 1.0%
STOP_PERDIDA_MAX_PCT = min(1.0, max(0.1, float(os.getenv("STOP_PERDIDA_MAX_PCT") or 1.0)))
ACTIVACION_TOLERANCIA_CERO_PCT = float(os.getenv("ACTIVACION_TOLERANCIA_CERO_PCT") or 0.35)
BLINDAJE_PISO_REAL_PCT = float(os.getenv("BLINDAJE_PISO_REAL_PCT") or 0.15)

# Salida desde pico: sin techo de subida; si toca máximo y retrocede 0.30% sin continuar, cierra
RETROCESO_PICO_SALIDA_PCT = float(os.getenv("RETROCESO_PICO_SALIDA_PCT") or 0.30)

TECHO_CAMBIO_24H_ENTRADA_PCT = float(os.getenv("TECHO_CAMBIO_24H_ENTRADA_PCT") or 11.5)
MAX_CORTES_VETO_MONEDA = int(float(os.getenv("MAX_CORTES_VETO_MONEDA") or 2))

MODO_RAPIDO_2M = (os.getenv("MODO_RAPIDO_2M") or "0").strip().lower() in {"1", "true", "yes", "si"}
if os.getenv("DURACION_RAPIDA_SEGUNDOS") not in (None, ""):
    DURACION_RAPIDA_SEGUNDOS = float(os.getenv("DURACION_RAPIDA_SEGUNDOS") or 0.0)
elif os.getenv("DURACION_SESION_MIN") not in (None, ""):
    DURACION_RAPIDA_SEGUNDOS = max(0.0, float(os.getenv("DURACION_SESION_MIN") or 0.0) * 60.0)
else:
    DURACION_RAPIDA_SEGUNDOS = 120.0 if MODO_RAPIDO_2M else 0.0

OPERACION_CONTINUA_SIN_PARAR_EN_META = (
    os.getenv("OPERACION_CONTINUA_SIN_PARAR_EN_META") or "1"
).strip().lower() in {"1", "true", "yes", "si"}

CAPITAL_BASE_USD = float(os.getenv("CAPITAL_BASE_USD") or 3500.0)
TRADERS_POR_GRUPO = 3
ASIGNACION_USD_DEFAULT = round(CAPITAL_BASE_USD / TRADERS_POR_GRUPO, 2)
META_SEMANAL_USD = float(os.getenv("META_SEMANAL_USD") or 600.0)
DIAS_SPRINT = max(1, int(float(os.getenv("DIAS_SPRINT") or 5)))

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX",
}


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def semana_iso_art(dt: datetime = None) -> str:
    d = dt or ahora_art()
    iso_y, iso_w, _ = d.isocalendar()
    return f"{iso_y}-W{iso_w:02d}"


def a_float(val, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else float(default)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return float(default)
    try:
        f = float(m.group(0))
        return f if math.isfinite(f) else float(default)
    except Exception:
        return float(default)


def a_bool(val, default: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    if isinstance(val, str):
        s = val.strip().lower()
        if s in {"1", "true", "yes", "si", "sí", "ok", "activo", "activa"}:
            return True
        if s in {"0", "false", "no", "inactivo", "inactiva"}:
            return False
    return default


def normalizar_ticker(raw) -> str:
    if not raw:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    if not s or s in EXCL_BASE or s.isdigit() or not re.match(r"^[A-Z0-9]+$", s):
        return ""
    return s


def _buscar_archivo_local(nombre: str) -> str:
    if os.path.isfile(nombre):
        return nombre
    hallados = glob.glob(f"**/{nombre}", recursive=True)
    if hallados:
        hallados.sort(key=lambda p: -os.path.getmtime(p))
        return hallados[0]
    return ""


def cargar_fuente_espejo(fuentes: list, session: requests.Session) -> tuple:
    for fuente in fuentes:
        if not fuente:
            continue
        if fuente.startswith(("http://", "https://")):
            try:
                resp = session.get(fuente, timeout=6)
                if resp.status_code == 200:
                    data = resp.json()
                    if isinstance(data, dict) and data:
                        return data, fuente
            except Exception:
                continue
        else:
            ruta = _buscar_archivo_local(fuente)
            if ruta:
                try:
                    with open(ruta, "r", encoding="utf-8") as f:
                        data = json.load(f)
                    if isinstance(data, dict) and data:
                        return data, ruta
                except Exception:
                    continue
    return {}, "NO_DISPONIBLE"


def _es_pre_gatillo(item: dict, forzar_pre: bool = False) -> bool:
    if forzar_pre:
        return True
    for k in ("en_pre_gatillo", "pre_gatillo", "pregatillo", "gatillo_listo"):
        if k in item and a_bool(item.get(k), False):
            return True
    texto = " ".join(
        str(item.get(c) or "")
        for c in ("estado", "senales", "motivo", "origen", "origen_senal", "etapa", "fase", "bb_1h")
    ).lower()
    return ("pre_gatillo" in texto or "pre-gatillo" in texto or "pregatillo" in texto)


def _es_comprimida(item: dict) -> bool:
    for k in ("comprimida", "en_compresion", "compresion_activa", "squeeze"):
        if k in item and a_bool(item.get(k), False):
            return True
    texto = " ".join(
        str(item.get(c) or "")
        for c in ("estado", "senales", "motivo", "bb_1h", "bb_5m", "compresion", "estructura")
    ).lower()
    if "comprim" in texto or "squeeze" in texto or "estrech" in texto:
        return True
    ancho_bb = a_float(item.get("bb_width_pct") or item.get("ancho_bb_pct") or item.get("bb_ancho"), -1.0)
    if 0.0 < ancho_bb <= 2.5:
        return True
    return False


def recopilar_asistente_jefe(datos_matriz: dict, datos_preexp: dict) -> dict:
    """
    ASISTENTE + JEFE:
    Recopila y filtra desde Matriz Central y Bot Pre-Explosión SOLO monedas con
    dato PRE-GATILLO y/o COMPRIMIDAS, dejándolas listas para que el Trader opere.
    """
    rojas_listas = {}
    verdes_listas = {}
    orden_rojas = []
    orden_verdes = []
    descartadas = []

    def _procesar_item(item: dict, rama_default: str, origen_base: str, forzar_pre: bool = False):
        if not isinstance(item, dict):
            return
        tk = normalizar_ticker(item.get("ticker") or item.get("symbol") or item.get("moneda"))
        if not tk:
            return

        pre_ok = _es_pre_gatillo(item, forzar_pre=forzar_pre)
        comp_ok = _es_comprimida(item)

        if EXIGIR_PREGATILLO_O_COMPRIMIDA and not (pre_ok or comp_ok):
            descartadas.append(tk)
            return

        condicion_tag = []
        if pre_ok:
            condicion_tag.append("PRE_GATILLO")
        if comp_ok:
            condicion_tag.append("COMPRIMIDA")
        condicion_str = "+".join(condicion_tag) if condicion_tag else "CADENA_DIRECTA"

        rama = str(item.get("rama") or item.get("fase") or rama_default).upper()
        es_verde = "VERDE" in rama and not pre_ok

        registro = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "rama": "VERDE" if es_verde else "ROJO",
            "es_pre_gatillo": pre_ok,
            "es_comprimida": comp_ok,
            "condicion_jefe": condicion_str,
            "score": a_float(item.get("score") or item.get("blindaje"), 75.0),
            "alineacion_5m": str(item.get("alineacion_5m") or item.get("tf_5m") or condicion_str),
            "bb_1h": str(item.get("bb_1h") or ("Comprimida / Pre-Gatillo" if (pre_ok or comp_ok) else "Señal")),
            "precio_ref": a_float(item.get("precio_ref") or item.get("precio_actual") or item.get("precio"), 0.0),
            "soporte_compresion": a_float(item.get("soporte") or item.get("stop_loss") or item.get("sl"), 0.0),
            "horizonte": str(item.get("horizonte") or ("Sin techo subida / Salida -0.30% pico" if pre_ok else "2-5 días")),
            "origen_jefe": f"[ASISTENTE+JEFE:{condicion_str}] {origen_base}",
        }

        if es_verde:
            if tk not in verdes_listas:
                orden_verdes.append(tk)
            verdes_listas[tk] = registro
        else:
            if tk not in rojas_listas:
                orden_rojas.append(tk)
            rojas_listas[tk] = registro

    if isinstance(datos_matriz, dict) and datos_matriz:
        for it in (
            (datos_matriz.get("etapa_4_mesa_trader_rojas") or {}).get("ordenes_listas_p1_p2")
            or (datos_matriz.get("etapa_4_mesa_trader_rojas") or {}).get("top_10_priorizadas")
            or []
        ):
            _procesar_item(it, "ROJO", "MATRIZ_CENTRAL", forzar_pre=False)

        for it in (datos_matriz.get("etapa_3_mesa_trader_verdes") or []):
            _procesar_item(it, "VERDE", "MATRIZ_CENTRAL", forzar_pre=False)

    if isinstance(datos_preexp, dict) and datos_preexp:
        for it in (
            datos_preexp.get("top_10_potencial")
            or datos_preexp.get("candidatas_pre_explosion")
            or datos_preexp.get("monedas_comprimidas")
            or []
        ):
            _procesar_item(it, "ROJO", "BOT_PRE_EXPLOSION", forzar_pre=True)

    lista_rojas = sorted([rojas_listas[t] for t in orden_rojas], key=lambda x: (-x["score"], x["ticker"]))
    lista_verdes = sorted([verdes_listas[t] for t in orden_verdes], key=lambda x: (-x["score"], x["ticker"]))
    habilitados = list(dict.fromkeys([x["ticker"] for x in lista_rojas] + [x["ticker"] for x in lista_verdes]))

    return {
        "rojas": lista_rojas[:12],
        "verdes": lista_verdes[:12],
        "habilitados": habilitados,
        "descartadas": sorted(list(set(descartadas))),
    }


def consultar_precios_espejo_binance(session: requests.Session, tickers_consulta: list) -> dict:
    """
    Espejo de cotización en vivo: consulta Binance ÚNICAMENTE para monedas
    aprobadas por Asistente+Jefe, posiciones abiertas y monedas en vigilancia post-cierre.
    """
    objetivos = [normalizar_ticker(t) for t in (tickers_consulta or [])]
    objetivos = [t for t in dict.fromkeys(objetivos) if t]
    if not objetivos:
        return {"mapa": {}, "ganadoras_vivo": [], "live_ok": False}

    objetivos_set = set(objetivos)
    tickers_raw = []
    for base in BINANCE_BASE_URLS:
        try:
            if len(objetivos) <= 25:
                syms_json = json.dumps([f"{t}USDT" for t in objetivos])
                r = session.get(f"{base}/api/v3/ticker/24hr", params={"symbols": syms_json}, timeout=8)
                if r.status_code == 200 and isinstance(r.json(), list):
                    tickers_raw = r.json()
                    break
            r = session.get(f"{base}/api/v3/ticker/24hr", timeout=10)
            if r.status_code == 200 and isinstance(r.json(), list):
                tickers_raw = r.json()
                break
        except Exception:
            continue

    mapa = {}
    ganadoras = []
    for t in tickers_raw:
        if not isinstance(t, dict):
            continue
        tk = normalizar_ticker(t.get("symbol"))
        if tk not in objetivos_set:
            continue
        precio = a_float(t.get("lastPrice"), 0.0)
        if precio <= 0:
            continue
        bid = a_float(t.get("bidPrice"), precio)
        ask = a_float(t.get("askPrice"), precio)
        high_24h = a_float(t.get("highPrice"), precio)
        low_24h = a_float(t.get("lowPrice"), precio)
        spread_pct = round(((ask - bid) / ask) * 100.0, 3) if ask > 0 and ask >= bid else 0.0
        pct_24h = round(a_float(t.get("priceChangePercent"), 0.0), 2)
        vol_usdt = round(a_float(t.get("quoteVolume"), 0.0), 2)

        item = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "precio": precio,
            "bid": bid,
            "ask": ask,
            "high_24h": high_24h,
            "low_24h": low_24h,
            "spread_pct": spread_pct,
            "cambio_24h": pct_24h,
            "vol_usdt": vol_usdt,
        }
        mapa[tk] = item
        if pct_24h >= 8.0 and vol_usdt >= 100_000.0:
            ganadoras.append(item)

    ganadoras.sort(key=lambda x: (-x["cambio_24h"], -x["vol_usdt"]))
    return {"mapa": mapa, "ganadoras_vivo": ganadoras[:12], "live_ok": bool(mapa)}


def evaluar_proteccion_y_salida_pico(
    precio_entrada: float,
    pico_subida: float,
    precio_actual: float,
    precio_anterior: float,
    soporte_inicial: float = 0.0,
) -> dict:
    """
    Evalúa la posición viva con las reglas exactas:
    1. Sin techo de subida: mientras siga subiendo, acompaña indefinidamente.
    2. Tolerancia 0 a pérdida / Tope máximo de pérdida <= 1.0%:
       - Stop duro inicial nunca mayor a -STOP_PERDIDA_MAX_PCT% (-1.0%).
       - Al superar +ACTIVACION_TOLERANCIA_CERO_PCT% (+0.35%), sube el piso a +BLINDAJE_PISO_REAL_PCT% (+0.15%).
    3. Gatillo de salida desde máximo:
       - Si la moneda alcanzó ganancia y retrocede >= RETROCESO_PICO_SALIDA_PCT% (0.30%) desde su pico_subida,
         y confirma que no va a seguir subiendo (precio_actual <= precio_anterior o cae bajo piso), cierra.
    """
    if precio_entrada <= 0 or precio_actual <= 0:
        return {
            "stop_activo": 0.0,
            "debe_cerrar": False,
            "motivo_cierre": "",
            "tipo_salida": "",
            "etapa": "SIN_DATOS",
            "max_subida_pct": 0.0,
            "retroceso_pico_pct": 0.0,
        }

    max_subida_pct = max(0.0, ((pico_subida - precio_entrada) / precio_entrada) * 100.0)
    retroceso_pico_pct = max(0.0, ((pico_subida - precio_actual) / pico_subida) * 100.0) if pico_subida > 0 else 0.0
    rend_actual_pct = ((precio_actual - precio_entrada) / precio_entrada) * 100.0

    # Stop duro: nunca permite pérdida mayor al 1.0% (STOP_PERDIDA_MAX_PCT)
    stop_duro = precio_entrada * (1.0 - STOP_PERDIDA_MAX_PCT / 100.0)
    if 0 < soporte_inicial < precio_entrada:
        dist_sop_pct = ((precio_entrada - soporte_inicial) / precio_entrada) * 100.0
        if 0.2 <= dist_sop_pct <= STOP_PERDIDA_MAX_PCT:
            stop_duro = max(stop_duro, soporte_inicial)

    # Tolerancia 0 a pérdida una vez que despega
    en_ganancia_protegida = max_subida_pct >= ACTIVACION_TOLERANCIA_CERO_PCT
    piso_tolerancia_cero = precio_entrada * (1.0 + BLINDAJE_PISO_REAL_PCT / 100.0) if en_ganancia_protegida else stop_duro

    # Gatillo de salida por retroceso de 0.30% desde el máximo alcanzado
    nivel_salida_pico = pico_subida * (1.0 - RETROCESO_PICO_SALIDA_PCT / 100.0)
    stop_activo = max(stop_duro, piso_tolerancia_cero, nivel_salida_pico if en_ganancia_protegida else stop_duro)

    no_sigue_subiendo = (precio_anterior <= 0) or (precio_actual <= precio_anterior)

    # Caso 1: Tocó pérdida máxima permitida (<= -1.0%)
    if precio_actual <= stop_duro:
        return {
            "stop_activo": round(stop_duro, 8),
            "debe_cerrar": True,
            "motivo_cierre": f"Límite pérdida máx -{STOP_PERDIDA_MAX_PCT:.2f}% alcanzado ({rend_actual_pct:+.2f}%)",
            "tipo_salida": "STOP_MAX_1PCT",
            "etapa": "CORTE_TOPE_1PCT",
            "max_subida_pct": round(max_subida_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
        }

    # Caso 2: Ya estaba en ganancia protegida (tolerancia 0 a pérdida) y cae al piso
    if en_ganancia_protegida and precio_actual <= piso_tolerancia_cero:
        return {
            "stop_activo": round(stop_activo, 8),
            "debe_cerrar": True,
            "motivo_cierre": f"Tolerancia 0 a pérdida activada (+{BLINDAJE_PISO_REAL_PCT:.2f}% asegurado | máx +{max_subida_pct:.2f}%)",
            "tipo_salida": "TOLERANCIA_CERO_PISO",
            "etapa": "CIERRE_TOLERANCIA_0",
            "max_subida_pct": round(max_subida_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
        }

    # Caso 3: Tocó un máximo en ganancia, retrocede >= 0.30% y confirma que no sigue subiendo
    if en_ganancia_protegida and retroceso_pico_pct >= RETROCESO_PICO_SALIDA_PCT and no_sigue_subiendo:
        return {
            "stop_activo": round(stop_activo, 8),
            "debe_cerrar": True,
            "motivo_cierre": (
                f"Salida desde máximo: tocó +{max_subida_pct:.2f}% y retrocedió -{retroceso_pico_pct:.2f}% "
                f"(>= {RETROCESO_PICO_SALIDA_PCT:.2f}%) sin continuar subida -> cierra en {rend_actual_pct:+.2f}%"
            ),
            "tipo_salida": "SALIDA_RETROCESO_PICO_030",
            "etapa": "CIERRE_MAXIMO_PICO",
            "max_subida_pct": round(max_subida_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
        }

    etapa = (
        f"SIN_TECHO_SUBIDA (+{max_subida_pct:.2f}% máx | gatillo salida -{RETROCESO_PICO_SALIDA_PCT:.2f}% pico | tol. 0 pérdida)"
        if en_ganancia_protegida
        else f"INICIO_PROTEGIDO (stop máx -{STOP_PERDIDA_MAX_PCT:.2f}% | tol. 0 al +{ACTIVACION_TOLERANCIA_CERO_PCT:.2f}%)"
    )
    return {
        "stop_activo": round(stop_activo, 8),
        "debe_cerrar": False,
        "motivo_cierre": "",
        "tipo_salida": "",
        "etapa": etapa,
        "max_subida_pct": round(max_subida_pct, 2),
        "retroceso_pico_pct": round(retroceso_pico_pct, 2),
    }


def evaluar_habilitacion_entrada(cand: dict, aprendizaje: dict, es_carril_rojo: bool) -> tuple:
    tk = cand["ticker"]
    penal = (aprendizaje.get("aprendizaje_por_moneda") or {}).get(tk) or {}
    cortes_prev = int(a_float(penal.get("cortes_contra"), 0))
    if cortes_prev >= MAX_CORTES_VETO_MONEDA or "VETADA" in str(penal.get("regla_aprendida") or "").upper():
        return False, f"VETADA_POR_CORTES ({cortes_prev}/{MAX_CORTES_VETO_MONEDA})"

    precio = a_float(cand.get("precio_actual"), 0.0)
    if precio <= 0:
        return False, "SIN_PRECIO_VIVO"

    spread = a_float(cand.get("spread_pct"), 0.0)
    if spread > 1.2:
        return False, f"SPREAD_ALTO ({spread:.3f}%)"

    vol = a_float(cand.get("vol_usdt"), 0.0)
    if vol > 0 and vol < 250_000.0:
        return False, f"VOLUMEN_BAJO ({vol:,.0f})"

    var_24h = a_float(cand.get("var_24h"), 0.0)
    if es_carril_rojo and var_24h > TECHO_CAMBIO_24H_ENTRADA_PCT:
        return False, f"FUERA_TECHO_24H ({var_24h:+.2f}% > {TECHO_CAMBIO_24H_ENTRADA_PCT}%)"

    return True, "LISTA_ENTRADA_JEFE"


def _registrar_cierre_operacion(
    aprendizaje: dict,
    trader_id: str,
    carril: str,
    ticker: str,
    precio_entrada: float,
    pico_subida: float,
    precio_salida: float,
    pnl_usd: float,
    tipo_salida: str,
    detalle: str,
    ts_art: str,
):
    rend_pct = round(((precio_salida - precio_entrada) / precio_entrada) * 100.0, 2) if precio_entrada > 0 else 0.0
    max_subida_pct = round(max(0.0, ((pico_subida - precio_entrada) / precio_entrada) * 100.0), 2) if precio_entrada > 0 else 0.0
    es_ganancia = pnl_usd > 0

    aprendizaje["trades_cerrados"] = int(a_float(aprendizaje.get("trades_cerrados"), 0)) + 1
    if es_ganancia:
        aprendizaje["ganadoras"] = int(a_float(aprendizaje.get("ganadoras"), 0)) + 1
    else:
        aprendizaje["perdedoras"] = int(a_float(aprendizaje.get("perdedoras"), 0)) + 1

    aprendizaje["pnl_cerrado_sprint_usd"] = round(a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0) + pnl_usd, 2)

    atribucion = "EN_REGLA"
    if not es_ganancia:
        if max_subida_pct < 0.35:
            atribucion = "PASE_ASISTENTE_JEFE"
            aprendizaje["fallos_asistente_jefe"] = int(a_float(aprendizaje.get("fallos_asistente_jefe"), 0)) + 1
        else:
            atribucion = "EJECUCION_TRADER"
            aprendizaje["fallos_trader_ejecucion"] = int(a_float(aprendizaje.get("fallos_trader_ejecucion"), 0)) + 1

        deudas = aprendizaje.setdefault("deuda_recuperacion_trader", {})
        deudas[trader_id] = round(a_float(deudas.get(trader_id), 0.0) + abs(pnl_usd), 2)

        por_moneda = aprendizaje.setdefault("aprendizaje_por_moneda", {})
        info_m = dict(por_moneda.get(ticker) or {})
        cortes = int(a_float(info_m.get("cortes_contra"), 0)) + 1
        info_m["cortes_contra"] = cortes
        if cortes >= MAX_CORTES_VETO_MONEDA:
            info_m["regla_aprendida"] = f"VETADA tras {cortes} cortes en contra (último {rend_pct:+.2f}%)"
        else:
            info_m["regla_aprendida"] = f"Advertencia: {cortes}/{MAX_CORTES_VETO_MONEDA} cortes en contra"
        por_moneda[ticker] = info_m

        bitacora = aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])
        bitacora.insert(0, {
            "hora": ts_art,
            "trader": trader_id,
            "ticker": ticker,
            "precio_entrada": precio_entrada,
            "pico": pico_subida,
            "precio_corte": precio_salida,
            "var_pct": rend_pct,
            "pnl_usd": round(pnl_usd, 2),
            "aprendizaje": f"{detalle} | Atribución={atribucion} | {info_m['regla_aprendida']}",
        })
        del bitacora[100:]
    else:
        deudas = aprendizaje.setdefault("deuda_recuperacion_trader", {})
        if a_float(deudas.get(trader_id), 0.0) > 0:
            deudas[trader_id] = round(max(0.0, a_float(deudas.get(trader_id), 0.0) - pnl_usd), 2)

    historial = aprendizaje.setdefault("historial_cierres", [])
    historial.insert(0, {
        "hora_cierre": ts_art,
        "trader": trader_id,
        "ticker": ticker,
        "tipo_salida": tipo_salida,
        "atribucion": atribucion,
        "precio_entrada": precio_entrada,
        "pico_subida": pico_subida,
        "max_subida_pct": max_subida_pct,
        "precio_salida": precio_salida,
        "rend_pct": rend_pct,
        "pnl_usd": round(pnl_usd, 2),
        "detalle": detalle,
    })
    del historial[150:]

    obs = aprendizaje.setdefault("observacion_post_cierre", [])
    obs.insert(0, {
        "hora_cierre": ts_art,
        "trader": trader_id,
        "ticker": ticker,
        "precio_entrada": precio_entrada,
        "precio_cierre": precio_salida,
        "pct_final": rend_pct,
        "ganancia_total_usd": round(pnl_usd, 2),
        "precio_vivo_post": precio_salida,
        "pico_post": precio_salida,
        "max_subida_post_pct": 0.0,
        "max_bajada_post_pct": 0.0,
        "tendencia_post": "EN_OBSERVACION",
        "veredicto_ia": "Monitoreando comportamiento tras cierre...",
    })
    del obs[50:]


def actualizar_observacion_post_cierre(aprendizaje: dict, mapa_mercado: dict):
    for reg in (aprendizaje.get("observacion_post_cierre") or []):
        tk = normalizar_ticker(reg.get("ticker"))
        m = mapa_mercado.get(tk)
        if not m:
            continue
        p_vivo = a_float(m.get("precio"), 0.0)
        p_cierre = a_float(reg.get("precio_cierre"), 0.0)
        if p_vivo <= 0 or p_cierre <= 0:
            continue
        pico_post = max(a_float(reg.get("pico_post"), p_cierre), p_vivo)
        sub_post = round(max(a_float(reg.get("max_subida_post_pct"), 0.0), ((pico_post - p_cierre) / p_cierre) * 100.0), 2)
        baj_post = round(min(a_float(reg.get("max_bajada_post_pct"), 0.0), ((p_vivo - p_cierre) / p_cierre) * 100.0), 2)
        reg["precio_vivo_post"] = p_vivo
        reg["pico_post"] = pico_post
        reg["max_subida_post_pct"] = sub_post
        reg["max_bajada_post_pct"] = baj_post
        if sub_post >= 3.0:
            reg["tendencia_post"] = f"SIGUIO_SUBIENDO (+{sub_post:.1f}%)"
            reg["veredicto_ia"] = "Rebotó tras retroceso de 0.30%; evaluar confirmación de 2 ciclos"
        elif baj_post <= -1.0:
            reg["tendencia_post"] = f"CAYO_TRAS_SALIDA ({baj_post:.1f}%)"
            reg["veredicto_ia"] = "Gatillo -0.30% desde máximo protegió toda la subida"
        else:
            reg["tendencia_post"] = "LATERAL_POST_CIERRE"
            reg["veredicto_ia"] = "Salida limpia cerca del techo"


def gestionar_traders_en_vivo(
    traders_previos: list,
    candidatas_jefe: list,
    mapa_mercado: dict,
    aprendizaje: dict,
    es_carril_rojo: bool,
    ts_art: str,
) -> list:
    """
    Motor vivo ciclo a ciclo:
    - Sin techo de subida: acompaña la moneda mientras siga subiendo.
    - Tolerancia 0 a pérdida en cuanto despega y pérdida máxima absoluta <= 1.0%.
    - Gatillo de salida: si toca máximo y retrocede 0.30% sin continuar subiendo, cierra al instante
      y rota al relevo aprobado por Asistente + Jefe.
    """
    prefijo = "TRADER_ROJO" if es_carril_rojo else "TRADER_VERDE"
    prev_por_nombre = {
        str(t.get("trader")): t
        for t in (traders_previos or [])
        if isinstance(t, dict) and t.get("trader")
    }

    tickers_en_uso = set()
    traders_actualizados = [None] * TRADERS_POR_GRUPO

    # Paso A: Actualizar posiciones abiertas
    for i in range(TRADERS_POR_GRUPO):
        nombre_tr = f"{prefijo}_{i + 1}"
        prev = prev_por_nombre.get(nombre_tr) or {}
        tk = normalizar_ticker(prev.get("ticker"))
        p_ent = a_float(prev.get("precio_entrada"), 0.0)
        fraccion_viva = a_float(prev.get("fraccion_viva"), 1.0 if (tk and p_ent > 0) else 0.0)
        estado_prev = str(prev.get("estado") or "")

        esta_abierta = (
            bool(tk)
            and p_ent > 0
            and fraccion_viva > 0.01
            and not estado_prev.startswith(("ESPERANDO_", "VETADA_", "FUERA_TECHO_", "SPREAD_ALTO"))
        )

        if not esta_abierta:
            continue

        m = mapa_mercado.get(tk)
        p_prev = a_float(prev.get("precio_actual"), p_ent)
        p_act = a_float((m or {}).get("precio"), p_prev)
        var_24h = a_float((m or {}).get("cambio_24h"), a_float(prev.get("var_24h"), 0.0))
        pico = max(a_float(prev.get("pico_subida"), p_ent), p_act, p_ent)
        soporte_ini = a_float(prev.get("soporte_compresion"), 0.0)
        asig_usd = a_float(prev.get("asignacion_usd"), ASIGNACION_USD_DEFAULT)
        rend_actual_pct = ((p_act - p_ent) / p_ent) * 100.0

        eval_sal = evaluar_proteccion_y_salida_pico(
            precio_entrada=p_ent,
            pico_subida=pico,
            precio_actual=p_act,
            precio_anterior=p_prev,
            soporte_inicial=soporte_ini,
        )

        if eval_sal["debe_cerrar"]:
            pnl_total_op = round((asig_usd * fraccion_viva) * (rend_actual_pct / 100.0), 2)
            _registrar_cierre_operacion(
                aprendizaje=aprendizaje,
                trader_id=nombre_tr,
                carril="ROJO" if es_carril_rojo else "VERDE",
                ticker=tk,
                precio_entrada=p_ent,
                pico_subida=pico,
                precio_salida=p_act,
                pnl_usd=pnl_total_op,
                tipo_salida=eval_sal["tipo_salida"],
                detalle=eval_sal["motivo_cierre"],
                ts_art=ts_art,
            )
            continue

        pnl_flotante_actual = round((asig_usd * fraccion_viva) * (rend_actual_pct / 100.0), 2)
        tickers_en_uso.add(tk)
        traders_actualizados[i] = {
            "trader": nombre_tr,
            "ranking_opcion": i + 1,
            "estado": f"ACOMPANANDO_SIN_TECHO ({eval_sal['etapa']})",
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "pct_vivo": "100%",
            "fraccion_viva": 1.0,
            "fase": "ROJO" if es_carril_rojo else "VERDE",
            "score": a_float(prev.get("score"), 80.0),
            "alineacion_5m": prev.get("alineacion_5m", "Cadena"),
            "bb_1h": prev.get("bb_1h", "Comprimida"),
            "lectura_tecnica_5m": f"Máx=+{eval_sal['max_subida_pct']:.2f}% | Retroceso={eval_sal['retroceso_pico_pct']:.2f}% | Gatillo salida=-{RETROCESO_PICO_SALIDA_PCT:.2f}%",
            "criterio_decision": prev.get("criterio_decision", "CADENA_ASISTENTE_JEFE"),
            "deuda_recuperacion_usd": a_float((aprendizaje.get("deuda_recuperacion_trader") or {}).get(nombre_tr), 0.0),
            "precio_entrada": p_ent,
            "soporte_compresion": soporte_ini,
            "pico_subida": pico,
            "max_subida_pct": eval_sal["max_subida_pct"],
            "retroceso_pico_pct": eval_sal["retroceso_pico_pct"],
            "precio_actual": p_act,
            "stop_loss": eval_sal["stop_activo"],
            "pnl_vivo_usd": pnl_flotante_actual,
            "atribucion": "EN_REGLA",
            "tp1": "SIN TECHO DE SUBIDA",
            "tp2": f"SALIDA -{RETROCESO_PICO_SALIDA_PCT:.2f}% DESDE MÁXIMO",
            "siguiente_relevo": "",
            "plan_escalonado": f"Sin techo subida | Tol. 0 pérdida / máx -{STOP_PERDIDA_MAX_PCT:.1f}% | Salida -{RETROCESO_PICO_SALIDA_PCT:.2f}% pico",
            "asignacion_usd": asig_usd,
            "var_24h": var_24h,
        }

    # Paso B: Asignar candidatas aprobadas por Asistente + Jefe a traders libres
    cola_disponible = [
        c for c in (candidatas_jefe or [])
        if c.get("ticker") and c["ticker"] not in tickers_en_uso
    ]

    for i in range(TRADERS_POR_GRUPO):
        if traders_actualizados[i] is not None:
            continue
        nombre_tr = f"{prefijo}_{i + 1}"
        deuda_tr = a_float((aprendizaje.get("deuda_recuperacion_trader") or {}).get(nombre_tr), 0.0)

        asignada = None
        motivo_no = "ESPERANDO_PREGATILLO_COMPRIMIDA"
        while cola_disponible:
            cand = cola_disponible.pop(0)
            ok_ent, mot = evaluar_habilitacion_entrada(cand, aprendizaje, es_carril_rojo)
            if ok_ent:
                asignada = cand
                break
            motivo_no = mot

        if asignada:
            tk = asignada["ticker"]
            tickers_en_uso.add(tk)
            p_ent = a_float(asignada["precio_actual"], 0.0)
            soporte_ini = a_float(asignada.get("soporte_compresion"), 0.0)
            eval_ini = evaluar_proteccion_y_salida_pico(p_ent, p_ent, p_ent, p_ent, soporte_ini)
            traders_actualizados[i] = {
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": f"ENTRADA_ACTIVA ({asignada['condicion_jefe']})",
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "pct_vivo": "100%",
                "fraccion_viva": 1.0,
                "fase": "ROJO" if es_carril_rojo else "VERDE",
                "score": asignada["score"],
                "alineacion_5m": asignada["alineacion_5m"],
                "bb_1h": asignada["bb_1h"],
                "lectura_tecnica_5m": f"PreGatillo={asignada['es_pre_gatillo']} | Comprimida={asignada['es_comprimida']} | {eval_ini['etapa']}",
                "criterio_decision": asignada["origen_jefe"],
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": p_ent,
                "soporte_compresion": soporte_ini,
                "pico_subida": p_ent,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "precio_actual": p_ent,
                "stop_loss": eval_ini["stop_activo"],
                "pnl_vivo_usd": 0.0,
                "atribucion": "EN_REGLA",
                "tp1": "SIN TECHO DE SUBIDA",
                "tp2": f"SALIDA -{RETROCESO_PICO_SALIDA_PCT:.2f}% DESDE MÁXIMO",
                "siguiente_relevo": "",
                "plan_escalonado": f"Sin techo subida | Tol. 0 pérdida / máx -{STOP_PERDIDA_MAX_PCT:.1f}% | Salida -{RETROCESO_PICO_SALIDA_PCT:.2f}% pico",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
                "var_24h": a_float(asignada.get("var_24h"), 0.0),
            }
        else:
            traders_actualizados[i] = {
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": motivo_no,
                "ticker": "—",
                "symbol": "—",
                "pct_vivo": "0%",
                "fraccion_viva": 0.0,
                "fase": "ROJO" if es_carril_rojo else "VERDE",
                "score": 0.0,
                "alineacion_5m": "—",
                "bb_1h": "—",
                "lectura_tecnica_5m": "Esperando señal pre-gatillo o comprimida desde Asistente + Jefe",
                "criterio_decision": "Sin moneda habilitada disponible",
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": 0.0,
                "soporte_compresion": 0.0,
                "pico_subida": 0.0,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "precio_actual": 0.0,
                "stop_loss": 0.0,
                "pnl_vivo_usd": 0.0,
                "atribucion": "EN_REGLA",
                "tp1": "—",
                "tp2": "—",
                "siguiente_relevo": "Esperando relevo Jefe",
                "plan_escalonado": "Sin posición abierta",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
                "var_24h": 0.0,
            }

    # Paso C: Completar etiqueta de siguiente relevo en cola
    relevos_restantes = [c for c in cola_disponible if c.get("ticker") not in tickers_en_uso]
    for idx_t, tr in enumerate(traders_actualizados):
        rel = relevos_restantes[idx_t] if idx_t < len(relevos_restantes) else (relevos_restantes[0] if relevos_restantes else None)
        deuda_tr = a_float(tr.get("deuda_recuperacion_usd"), 0.0)
        if rel:
            base_rel = f"{rel['ticker']} @ ${rel['precio_actual']}"
            tr["siguiente_relevo"] = f"{base_rel} [Rec +{deuda_tr:.2f}$]" if deuda_tr > 0 else base_rel
        else:
            tr["siguiente_relevo"] = "Esperando señal Asistente + Jefe"

    return traders_actualizados


def escribir_json_atomico(ruta: str, payload: dict) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta and not os.path.exists(carpeta):
        os.makedirs(carpeta, exist_ok=True)
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, ruta)


def escribir_texto_atomico(ruta: str, texto: str) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta and not os.path.exists(carpeta):
        os.makedirs(carpeta, exist_ok=True)
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(texto)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, ruta)


def generar_excel_8_pestanas(est: dict, ruta_excel: str) -> str:
    wb = Workbook()
    wb.remove(wb.active)

    ts_art = str(est.get("actualizado_art") or ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"))

    font_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")
    fill_banner = PatternFill(fill_type="solid", start_color="FF0F172A", end_color="FF0F172A")

    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    fill_header = PatternFill(fill_type="solid", start_color="FF1E293B", end_color="FF1E293B")

    font_data = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
    font_data_bold = Font(name="Calibri", size=10, bold=True, color="FF0F172A")

    fill_verde = PatternFill(fill_type="solid", start_color="FFDCFCE7", end_color="FFDCFCE7")
    fill_amarillo = PatternFill(fill_type="solid", start_color="FFFEF3C7", end_color="FFFEF3C7")
    fill_rojo = PatternFill(fill_type="solid", start_color="FFFEE2E2", end_color="FFFEE2E2")
    fill_azul = PatternFill(fill_type="solid", start_color="FFDBEAFE", end_color="FFDBEAFE")

    thin_side = Side(style="thin", color="FFCBD5E1")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_right = Alignment(horizontal="right", vertical="center", wrap_text=True)

    def _banner(ws, titulo: str, max_col: int, row: int = 1):
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=max_col)
        c = ws.cell(row, 1, titulo)
        c.font = font_banner
        c.fill = fill_banner
        c.alignment = align_left
        ws.row_dimensions[row].height = 24

    def _headers(ws, cols: list, row: int = 3):
        ws.row_dimensions[row].height = 22
        for idx, h in enumerate(cols, 1):
            c = ws.cell(row, idx, h)
            c.font = font_header
            c.fill = fill_header
            c.alignment = align_center
            c.border = border_cell

    def _fila(ws, row: int, vals: list, fill=None, formatos: dict = None, alineaciones: dict = None):
        ws.row_dimensions[row].height = 20
        formatos = formatos or {}
        alineaciones = alineaciones or {}
        for idx, val in enumerate(vals, 1):
            c = ws.cell(row, idx, val)
            c.font = font_data_bold if idx == 1 else font_data
            if fill is not None:
                c.fill = fill
            c.border = border_cell
            if idx in formatos:
                c.number_format = formatos[idx]
            if idx in alineaciones:
                c.alignment = alineaciones[idx]
            elif isinstance(val, (int, float)):
                c.alignment = align_right
            else:
                c.alignment = align_left

    def _anchos(ws, anchos: dict):
        for col_letra, w in anchos.items():
            ws.column_dimensions[col_letra].width = w

    # 1. 1_GRUPO_TRADER_VERDE
    ws1 = wb.create_sheet("1_GRUPO_TRADER_VERDE")
    ws1.views.sheetView[0].showGridLines = True
    _banner(ws1, f"VIÑETA 1A • 3 TRADERS VERDES (SIN TECHO SUBIDA • SALIDA -{RETROCESO_PICO_SALIDA_PCT:.2f}% DESDE PICO) • {ts_art}", 10, row=1)
    _headers(ws1, [
        "Trader", "Estado", "Moneda", "Entrada ($)", "Actual ($)",
        "PnL Vivo ($)", "Gatillo Salida / Stop ($)", "Regla Salida", "Relevo", "Plan Operativo"
    ], row=3)

    v1 = est.get("vineta_1_grupo_trader_verde") or {}
    for idx_r, tr in enumerate(v1.get("traders") or [], 4):
        _fila(
            ws1,
            idx_r,
            [
                tr.get("trader", ""),
                tr.get("estado", ""),
                tr.get("ticker", "—"),
                a_float(tr.get("precio_entrada"), 0.0),
                a_float(tr.get("precio_actual"), 0.0),
                a_float(tr.get("pnl_vivo_usd"), 0.0),
                a_float(tr.get("stop_loss"), 0.0),
                str(tr.get("tp2") or f"SALIDA -{RETROCESO_PICO_SALIDA_PCT:.2f}% PICO"),
                tr.get("siguiente_relevo", ""),
                tr.get("plan_escalonado", ""),
            ],
            fill=fill_verde,
            alineaciones={3: align_center},
        )

    _banner(ws1, "RADAR 10 • PRE-GATILLO / COMPRIMIDAS VERDES ASISTENTE + JEFE", 10, row=9)
    _headers(ws1, [
        "#", "Moneda", "Condición Jefe", "Aprobada", "Horizonte",
        "Precio Actual ($)", "Stop Máx -1% ($)", "Regla Salida", "Var 24h %", "Score"
    ], row=10)

    radar_10 = v1.get("radar_10_cazador_tactico") or []
    if radar_10:
        for idx_r, item in enumerate(radar_10[:10], 11):
            _fila(
                ws1,
                idx_r,
                [
                    item.get("rank_cazador", idx_r - 10),
                    item.get("ticker", ""),
                    item.get("estado_seguimiento", ""),
                    "SÍ" if item.get("aprobada_jefe", True) else "NO",
                    item.get("horizonte", "2-5 días"),
                    a_float(item.get("precio_actual"), 0.0),
                    a_float(item.get("stop_loss"), 0.0),
                    f"SALIDA -{RETROCESO_PICO_SALIDA_PCT:.2f}% PICO",
                    a_float(item.get("var_24h"), 0.0) / 100.0,
                    a_float(item.get("blindaje"), 0.0),
                ],
                formatos={9: "+0.00%;-0.00%;0.00%"},
                alineaciones={1: align_center, 2: align_center, 4: align_center},
            )
    else:
        _fila(ws1, 11, ["Sin monedas verdes con pre-gatillo/compresión en este ciclo."] + [None] * 9)

    _anchos(ws1, {
        "A": 22, "B": 38, "C": 26, "D": 14, "E": 16,
        "F": 16, "G": 20, "H": 28, "I": 24, "J": 52
    })

    # 2. 2_GRUPO_TRADER_ROJO
    ws2 = wb.create_sheet("2_GRUPO_TRADER_ROJO")
    ws2.views.sheetView[0].showGridLines = True
    _banner(
        ws2,
        f"VIÑETA 2 • GRUPO TRADER ROJO (SIN TECHO SUBIDA • SALIDA -{RETROCESO_PICO_SALIDA_PCT:.2f}% DESDE MÁXIMO • PÉRDIDA MÁX <= {STOP_PERDIDA_MAX_PCT:.1f}%) • {ts_art}",
        15,
        row=1,
    )
    _headers(ws2, [
        "Trader", "Estado", "Moneda", "% Vivo", "Entrada ($)",
        "Pico Subida ($)", "Max Subida %", "Retroceso Pico %", "Actual ($)",
        "Gatillo Salida / Stop ($)", "A Recuperar ($)", "PnL Vivo ($)", "Atribución",
        "Paso +1 (Relevo)", "Plan de Salida"
    ], row=3)

    v2 = est.get("vineta_2_grupo_trader_rojo") or {}
    for idx_r, tr in enumerate(v2.get("traders") or [], 4):
        _fila(
            ws2,
            idx_r,
            [
                tr.get("trader", ""),
                tr.get("estado", ""),
                tr.get("ticker", "—"),
                tr.get("pct_vivo", "0%"),
                a_float(tr.get("precio_entrada"), 0.0),
                a_float(tr.get("pico_subida"), 0.0),
                a_float(tr.get("max_subida_pct"), 0.0),
                a_float(tr.get("retroceso_pico_pct"), 0.0),
                a_float(tr.get("precio_actual"), 0.0),
                a_float(tr.get("stop_loss"), 0.0),
                a_float(tr.get("deuda_recuperacion_usd"), 0.0),
                a_float(tr.get("pnl_vivo_usd"), 0.0),
                tr.get("atribucion", "EN_REGLA"),
                tr.get("siguiente_relevo", ""),
                tr.get("plan_escalonado", ""),
            ],
            fill=fill_amarillo,
            alineaciones={3: align_center, 4: align_center, 13: align_center},
        )

    _anchos(ws2, {
        "A": 18, "B": 42, "C": 12, "D": 10, "E": 14,
        "F": 16, "G": 14, "H": 16, "I": 14, "J": 20,
        "K": 16, "L": 14, "M": 14, "N": 34, "O": 52
    })

    # 3. 3_MESA_LIMPIA_JEFE
    ws3 = wb.create_sheet("3_MESA_LIMPIA_JEFE")
    ws3.views.sheetView[0].showGridLines = True
    _banner(ws3, "VIÑETA 3 • MESA ASISTENTE + JEFE (SOLO PRE-GATILLO Y COMPRIMIDAS PARA EL TRADER)", 6, row=1)
    _headers(ws3, ["Rama", "Moneda", "Aprobada Jefe", "Precio Ref ($)", "Var 24h %", "Condición Pre-Gatillo / Comprimida"], row=3)

    mesa_rojas = (est.get("vineta_3_mesa_limpia_jefe") or {}).get("rojas") or []
    if mesa_rojas:
        for idx_r, item in enumerate(mesa_rojas[:10], 4):
            _fila(
                ws3,
                idx_r,
                [
                    item.get("rama", "ROJO_JEFE"),
                    item.get("ticker", ""),
                    "SÍ" if item.get("aprobada_jefe", True) else "NO",
                    a_float(item.get("precio_ref"), 0.0),
                    a_float(item.get("var_24h"), 0.0) / 100.0,
                    item.get("motivo_jefe", ""),
                ],
                fill=fill_rojo,
                formatos={5: "+0.00%;-0.00%;0.00%"},
                alineaciones={2: align_center, 3: align_center},
            )
    else:
        _fila(ws3, 4, ["ROJO_JEFE", "—", "NO", 0.0, 0.0, "Sin monedas con pre-gatillo ni compresión emitidas en este ciclo."], fill=fill_rojo)

    _anchos(ws3, {"A": 20, "B": 13, "C": 16, "D": 16, "E": 13, "F": 70})

    # 4. 4_APRENDIZAJE_CALCULADORA
    ws4 = wb.create_sheet("4_APRENDIZAJE_CALCULADORA")
    ws4.views.sheetView[0].showGridLines = True
    _banner(ws4, f"VIÑETA 4 • CALCULADORA Y REGLAS DE SALIDA DESDE MÁXIMO • {ts_art}", 2, row=1)
    _headers(ws4, ["Métrica / Parámetro", "Valor"], row=3)

    v4 = est.get("vineta_4_aprendizaje_y_calculadora") or {}
    apr = v4.get("aprendizaje") or {}
    calc = v4.get("calculadora_meta") or {}
    paquete = est.get("paquete_asistente_jefe") or {}

    filas_v4 = [
        ("Versión Activa", apr.get("version_activa", VERSION_BOT)),
        ("Filtro Asistente + Jefe", "PRE_GATILLO y/o COMPRIMIDA (Cadena estricta)" if EXIGIR_PREGATILLO_O_COMPRIMIDA else "ABIERTA"),
        ("Fuente Matriz Central", paquete.get("origen_matriz", "NO_DISPONIBLE")),
        ("Fuente Pre-Explosión", paquete.get("origen_preexp", "NO_DISPONIBLE")),
        ("Monedas Listas para Trader", ", ".join(paquete.get("habilitados") or []) or "NINGUNA"),
        ("Tolerancia Pérdida / Tope", f"Tolerancia 0 pérdida al +{ACTIVACION_TOLERANCIA_CERO_PCT:.2f}% (piso +{BLINDAJE_PISO_REAL_PCT:.2f}%) | Pérdida máx absoluta <= -{STOP_PERDIDA_MAX_PCT:.2f}%"),
        ("Regla de Subida y Salida", f"SIN techo de subida | Al tocar máximo, si retrocede -{RETROCESO_PICO_SALIDA_PCT:.2f}% y no continúa subiendo -> cierra"),
        ("Capital Base Activo ($)", a_float(calc.get("capital_base_usd"), CAPITAL_BASE_USD)),
        ("Capital por Trader ($)", a_float(calc.get("capital_por_trader_usd"), ASIGNACION_USD_DEFAULT)),
        ("Meta Referencia Semanal ($)", a_float(calc.get("meta_semanal_usd"), META_SEMANAL_USD)),
        ("Ganancia Cobrada Cerrada ($)", a_float(calc.get("pnl_cerrado_sprint_usd"), 0.0)),
        ("PnL Flotante en Vivo ($)", a_float(calc.get("pnl_flotante_vivo_usd"), 0.0)),
        ("Ganancia Neta Semana ($)", a_float(calc.get("pnl_neto_semana_usd"), 0.0)),
        ("Deuda a Recuperar en Relevos ($)", a_float(calc.get("deuda_recuperacion_activa_usd"), 0.0)),
        ("Faltante para Meta ($)", a_float(calc.get("faltante_para_meta_usd"), META_SEMANAL_USD)),
        ("Sugerencia Principal IA", calc.get("sugerencia_principal_ia", "")),
    ]
    for idx_r, (k, v) in enumerate(filas_v4, 4):
        _fila(ws4, idx_r, [k, v], fill=fill_amarillo, alineaciones={2: align_left})

    _anchos(ws4, {"A": 44, "B": 86})

    # 5. 5_EJECUCION_PRE_GATILLO
    ws5 = wb.create_sheet("5_EJECUCION_PRE_GATILLO")
    ws5.views.sheetView[0].showGridLines = True
    _banner(ws5, "VIÑETA 5 • HISTORIAL COMPLETO DE COBROS, CORTES Y ROTACIONES", 12, row=1)
    _headers(ws5, [
        "Hora Cierre", "Trader", "Moneda", "Tipo Salida", "Atribución",
        "Entrada ($)", "Pico Subida ($)", "Max Subida %", "Precio Salida ($)",
        "Rend %", "PnL ($)", "Detalle y Relevo"
    ], row=3)

    historial = (est.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or []
    if historial:
        for idx_r, op in enumerate(historial, 4):
            pnl_op = a_float(op.get("pnl_usd"), 0.0)
            _fila(
                ws5,
                idx_r,
                [
                    op.get("hora_cierre", ts_art),
                    op.get("trader", ""),
                    op.get("ticker", ""),
                    op.get("tipo_salida", ""),
                    op.get("atribucion", ""),
                    a_float(op.get("precio_entrada"), 0.0),
                    a_float(op.get("pico_subida"), 0.0),
                    a_float(op.get("max_subida_pct"), 0.0),
                    a_float(op.get("precio_salida"), 0.0),
                    a_float(op.get("rend_pct"), 0.0),
                    pnl_op,
                    op.get("detalle", ""),
                ],
                fill=fill_verde if pnl_op > 0 else fill_rojo,
                alineaciones={3: align_center},
            )
    else:
        _fila(ws5, 4, ["Sin operaciones cerradas registradas en esta sesión."] + [None] * 11)

    _anchos(ws5, {
        "A": 24, "B": 16, "C": 12, "D": 24, "E": 19,
        "F": 14, "G": 16, "H": 14, "I": 16, "J": 12, "K": 13, "L": 72
    })

    # 6. 6_OBSERVACION_POST_CIERRE
    ws6 = wb.create_sheet("6_OBSERVACION_POST_CIERRE")
    ws6.views.sheetView[0].showGridLines = True
    _banner(ws6, "VIÑETA 6 • VIGILANCIA POST-CIERRE EN VIVO", 13, row=1)
    _headers(ws6, [
        "Hora Cierre", "Trader", "Moneda", "Entrada Op ($)", "Precio Cierre Final ($)",
        "% Final", "Ganancia Total Op ($)", "Precio Vivo Post ($)", "Pico Post-Cierre ($)",
        "Max Subida Post %", "Max Bajada Post %", "Tendencia Post-Cierre", "Veredicto IA de Mejora"
    ], row=3)

    obs_post = (est.get("vineta_6_observacion_post_cierre") or {}).get("registros") or []
    if obs_post:
        for idx_r, reg in enumerate(obs_post, 4):
            _fila(
                ws6,
                idx_r,
                [
                    reg.get("hora_cierre", ""),
                    reg.get("trader", ""),
                    reg.get("ticker", ""),
                    a_float(reg.get("precio_entrada"), 0.0),
                    a_float(reg.get("precio_cierre"), 0.0),
                    a_float(reg.get("pct_final"), 0.0),
                    a_float(reg.get("ganancia_total_usd"), 0.0),
                    a_float(reg.get("precio_vivo_post"), 0.0),
                    a_float(reg.get("pico_post"), 0.0),
                    a_float(reg.get("max_subida_post_pct"), 0.0),
                    a_float(reg.get("max_bajada_post_pct"), 0.0),
                    reg.get("tendencia_post", ""),
                    reg.get("veredicto_ia", ""),
                ],
                fill=fill_azul,
                alineaciones={3: align_center},
            )
    else:
        _fila(ws6, 4, ["Sin monedas en observación post-cierre."] + [None] * 12)

    _anchos(ws6, {
        "A": 24, "B": 15, "C": 12, "D": 16, "E": 22, "F": 12,
        "G": 20, "H": 20, "I": 20, "J": 18, "K": 18, "L": 24, "M": 46
    })

    # 7. 7_BITACORA_PERDIDAS_IA
    ws7 = wb.create_sheet("7_BITACORA_PERDIDAS_IA")
    ws7.views.sheetView[0].showGridLines = True
    _banner(ws7, "VIÑETA 7 • BITÁCORA DE PÉRDIDAS Y APRENDIZAJE", 9, row=1)
    _headers(ws7, [
        "Hora", "Trader", "Moneda", "Entrada ($)", "Pico ($)",
        "Corte ($)", "Var %", "PnL ($)", "Aprendizaje"
    ], row=3)

    bitacora = (est.get("vineta_7_bitacora_perdidas_ia") or {}).get("registros") or []
    if bitacora:
        for idx_r, reg in enumerate(bitacora, 4):
            _fila(
                ws7,
                idx_r,
                [
                    reg.get("hora", ts_art),
                    reg.get("trader", ""),
                    reg.get("ticker", ""),
                    a_float(reg.get("precio_entrada"), 0.0),
                    a_float(reg.get("pico"), 0.0),
                    a_float(reg.get("precio_corte"), 0.0),
                    a_float(reg.get("var_pct"), 0.0),
                    a_float(reg.get("pnl_usd"), 0.0),
                    reg.get("aprendizaje", ""),
                ],
                fill=fill_rojo,
                alineaciones={3: align_center},
            )
    else:
        _fila(ws7, 4, ["Sin pérdidas registradas en esta sesión."] + [None] * 8)

    _anchos(ws7, {
        "A": 24, "B": 16, "C": 12, "D": 14, "E": 14,
        "F": 14, "G": 12, "H": 13, "I": 68
    })

    # 8. 8_HISTORIAL_MEJORAS_IA
    ws8 = wb.create_sheet("8_HISTORIAL_MEJORAS_IA")
    ws8.views.sheetView[0].showGridLines = True
    _banner(ws8, "VIÑETA 8 • HISTORIAL DE MEJORAS DEL SISTEMA", 4, row=1)
    _headers(ws8, ["Fecha y Hora (ART)", "Versión", "Detalle de la Mejora Aplicada", "Reglas Activas"], row=3)

    mejoras = (est.get("vineta_8_historial_mejoras_ia") or {}).get("registros") or []
    if mejoras:
        for idx_r, reg in enumerate(mejoras, 4):
            reglas_str = reg.get("reglas_activas")
            if isinstance(reglas_str, dict):
                reglas_str = json.dumps(reglas_str, ensure_ascii=False)
            _fila(
                ws8,
                idx_r,
                [
                    reg.get("ts_art", ts_art),
                    reg.get("version", VERSION_BOT),
                    reg.get("mejora_aplicada", ""),
                    str(reglas_str or ""),
                ],
                fill=fill_azul,
            )
    else:
        _fila(ws8, 4, [ts_art, VERSION_BOT, "Sin cambios adicionales registrados.", "{}"], fill=fill_azul)

    _anchos(ws8, {"A": 26, "B": 40, "C": 68, "D": 56})

    carpeta_xlsx = os.path.dirname(os.path.abspath(ruta_excel))
    if carpeta_xlsx and not os.path.exists(carpeta_xlsx):
        os.makedirs(carpeta_xlsx, exist_ok=True)
    tmp_xlsx = f"{ruta_excel}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp.xlsx"
    wb.save(tmp_xlsx)
    os.replace(tmp_xlsx, ruta_excel)
    return ruta_excel


def registrar_en_excel_y_csv(
    est: dict,
    ciclo: int,
    detalle_accion: str,
    telegram_enviado: bool,
) -> dict:
    ahora_str = str(est.get("actualizado_art") or ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"))
    live_ok = bool((est.get("fuentes_vivo") or {}).get("binance_live_ok"))
    rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    verdes = (est.get("vineta_1_grupo_trader_verde") or {}).get("traders") or []

    resumen_rojas = " | ".join(
        f"{t.get('trader')}:{t.get('ticker')}({t.get('estado')})" for t in rojas
    )
    resumen_verdes = " | ".join(
        f"{t.get('trader')}:{t.get('ticker')}({t.get('estado')})" for t in verdes
    )

    fila_bitacora = [
        ahora_str,
        ciclo,
        VERSION_BOT,
        "LIVE_OK" if live_ok else "SIN_DATOS_LIVE",
        len(rojas),
        len(verdes),
        resumen_rojas,
        resumen_verdes,
        "ENVIADO" if telegram_enviado else "NO_ENVIADO",
        detalle_accion,
    ]

    carpeta_csv = os.path.dirname(os.path.abspath(ARCHIVO_CSV_BITACORA))
    if carpeta_csv and not os.path.exists(carpeta_csv):
        os.makedirs(carpeta_csv, exist_ok=True)
    existe_csv = os.path.isfile(ARCHIVO_CSV_BITACORA)
    with open(ARCHIVO_CSV_BITACORA, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if not existe_csv:
            w.writerow([
                "fecha_art", "ciclo", "version", "mercado_live",
                "cant_rojas", "cant_verdes", "traders_rojas",
                "traders_verdes", "telegram", "detalle_accion"
            ])
        w.writerow(fila_bitacora)

    generar_excel_8_pestanas(est, ARCHIVO_EXCEL_REGISTRO)

    return {
        "excel": ARCHIVO_EXCEL_REGISTRO,
        "csv": ARCHIVO_CSV_BITACORA,
        "fila_excel": ciclo,
    }


def _enviar_mensaje_tg(session: requests.Session, texto: str, usar_topic: bool = True) -> tuple:
    payload = {"chat_id": TELEGRAM_CHAT_ID, "text": texto[:3900]}
    if usar_topic and TELEGRAM_TOPIC_ID.isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    r = session.post(
        f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage",
        json=payload,
        timeout=10,
    )
    return r.status_code == 200, r.status_code, r.text


def _enviar_documento_tg(session: requests.Session, ruta_excel: str, usar_topic: bool = True) -> tuple:
    data_doc = {"chat_id": TELEGRAM_CHAT_ID}
    if usar_topic and TELEGRAM_TOPIC_ID.isdigit():
        data_doc["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    with open(ruta_excel, "rb") as f_xlsx:
        r_doc = session.post(
            f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument",
            data=data_doc,
            files={"document": (os.path.basename(ruta_excel), f_xlsx)},
            timeout=20,
        )
    return r_doc.status_code == 200, r_doc.status_code, r_doc.text


def enviar_telegram_si_configurado(
    session: requests.Session,
    texto: str,
    ruta_excel: str = "",
    incluir_excel: bool = False,
) -> bool:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print("⚠️ Telegram no configurado: falta TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID.")
        return False

    try:
        usar_topic = bool(TELEGRAM_TOPIC_ID.isdigit())
        ok_msg, code_msg, err_msg = _enviar_mensaje_tg(session, texto, usar_topic=usar_topic)
        if not ok_msg and usar_topic and "thread" in err_msg.lower():
            print(f"⚠️ Falló con topic {TELEGRAM_TOPIC_ID} ({code_msg}), reintentando en chat principal...")
            usar_topic = False
            ok_msg, code_msg, err_msg = _enviar_mensaje_tg(session, texto, usar_topic=False)

        if not ok_msg:
            print(f"⚠️ Telegram sendMessage ({code_msg}): {err_msg}")
            return False

        if incluir_excel and ruta_excel and os.path.isfile(ruta_excel):
            ok_doc, code_doc, err_doc = _enviar_documento_tg(session, ruta_excel, usar_topic=usar_topic)
            if not ok_doc and usar_topic and "thread" in err_doc.lower():
                ok_doc, code_doc, err_doc = _enviar_documento_tg(session, ruta_excel, usar_topic=False)
            if not ok_doc:
                print(f"⚠️ Telegram sendDocument ({code_doc}): {err_doc}")
        return True
    except Exception as e:
        print(f"⚠️ Error enviando a Telegram: {e}")
        return False


def formatear_resumen_operativo(
    est: dict,
    ciclo: int,
    detalle_accion: str = "",
    tg_ok: bool = False,
) -> str:
    rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    verdes = (est.get("vineta_1_grupo_trader_verde") or {}).get("traders") or []
    paquete = est.get("paquete_asistente_jefe") or {}
    lineas_r = [
        f"  • {t.get('trader')}: {t.get('ticker')} ({t.get('estado')}) | Max=+{a_float(t.get('max_subida_pct')):.2f}% | PnL=${a_float(t.get('pnl_vivo_usd')):+.2f} | Rel={t.get('siguiente_relevo')}"
        for t in rojas
    ]
    lineas_v = [
        f"  • {t.get('trader')}: {t.get('ticker')} ({t.get('estado')}) | Max=+{a_float(t.get('max_subida_pct')):.2f}% | PnL=${a_float(t.get('pnl_vivo_usd')):+.2f} | Rel={t.get('siguiente_relevo')}"
        for t in verdes
    ]
    destino_tg = f"{TELEGRAM_CHAT_ID} (topic {TELEGRAM_TOPIC_ID})" if TELEGRAM_TOPIC_ID else TELEGRAM_CHAT_ID
    habilitados_txt = ", ".join(paquete.get("habilitados") or []) or "ninguna"
    return (
        f"TRADER IA AUTÓNOMO [{est.get('version')}] • {est.get('actualizado_art')} • Ciclo #{ciclo}\n"
        f"Asistente+Jefe (Pre-Gatillo/Comprimidas): [{habilitados_txt}]\n"
        f"Acción: {detalle_accion or f'Sin techo subida | Salida -{RETROCESO_PICO_SALIDA_PCT:.2f}% desde máximo | Pérdida máx <= {STOP_PERDIDA_MAX_PCT:.1f}%'}\n"
        f"Binance Espejo: {((est.get('fuentes_vivo') or {}).get('binance_live_ok'))} | "
        f"Excel: {ARCHIVO_EXCEL_REGISTRO} | Telegram ({destino_tg}): {'OK' if tg_ok else 'NO_ENVIADO'}\n"
        f"Rojas:\n" + ("\n".join(lineas_r) if lineas_r else "  • Sin asignaciones") + "\n"
        f"Verdes:\n" + ("\n".join(lineas_v) if lineas_v else "  • Sin asignaciones")
    )


def construir_estado_trader_ia(
    estado_previo: dict,
    paquete_jefe: dict,
    mercado: dict,
    origen_matriz: str,
    origen_preexp: str,
) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    sem_iso = semana_iso_art(ahora_dt)
    mapa_mercado = mercado.get("mapa") or {}

    prev_v4 = ((estado_previo or {}).get("vineta_4_aprendizaje_y_calculadora") or {})
    aprendizaje = dict(prev_v4.get("aprendizaje") or {})
    aprendizaje.update({
        "version_activa": VERSION_BOT,
        "semana_activa": sem_iso,
        "modo_continuo_vivo": True,
        "exigir_pregatillo_o_comprimida": EXIGIR_PREGATILLO_O_COMPRIMIDA,
        "operacion_continua_sin_parar_en_meta": OPERACION_CONTINUA_SIN_PARAR_EN_META,
        "poll_vivo_segundos": POLL_VIVO_SEGUNDOS,
        "intervalo_reporte_min": INTERVALO_REPORTE_MIN,
        "intervalo_excel_min": INTERVALO_EXCEL_MIN,
        "stop_perdida_max_pct": STOP_PERDIDA_MAX_PCT,
        "activacion_tolerancia_cero_pct": ACTIVACION_TOLERANCIA_CERO_PCT,
        "blindaje_piso_real_pct": BLINDAJE_PISO_REAL_PCT,
        "retroceso_pico_salida_pct": RETROCESO_PICO_SALIDA_PCT,
        "techo_cambio_24h_entrada_pct": TECHO_CAMBIO_24H_ENTRADA_PCT,
        "modo_rapido_2m": MODO_RAPIDO_2M,
        "duracion_rapida_segundos": DURACION_RAPIDA_SEGUNDOS,
        "archivo_excel_registro": ARCHIVO_EXCEL_REGISTRO,
        "archivo_unico_integrado": True,
    })
    aprendizaje.setdefault("trades_cerrados", 0)
    aprendizaje.setdefault("ganadoras", 0)
    aprendizaje.setdefault("perdedoras", 0)
    aprendizaje.setdefault("pnl_cerrado_sprint_usd", 0.0)
    aprendizaje.setdefault("pnl_flotante_vivo_usd", 0.0)
    aprendizaje.setdefault("fallos_asistente_jefe", 0)
    aprendizaje.setdefault("fallos_trader_ejecucion", 0)
    aprendizaje.setdefault("deuda_recuperacion_trader", {
        "TRADER_ROJO_1": 0.0,
        "TRADER_ROJO_2": 0.0,
        "TRADER_ROJO_3": 0.0,
        "TRADER_VERDE_1": 0.0,
        "TRADER_VERDE_2": 0.0,
        "TRADER_VERDE_3": 0.0,
    })
    aprendizaje.setdefault("aprendizaje_por_moneda", {})
    aprendizaje.setdefault("historial_cierres", [])
    aprendizaje.setdefault("observacion_post_cierre", [])
    aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])
    aprendizaje.setdefault("historial_mejoras_sistema", [
        {
            "ts_art": ts_art,
            "version": VERSION_BOT,
            "mejora_aplicada": (
                "Sin techo de subida, con gatillo de salida por retroceso de 0.30% desde el máximo alcanzado "
                "cuando deja de subir; tolerancia 0 a pérdida tras despegue y pérdida máxima absoluta <= 1.0%."
            ),
            "reglas_activas": json.dumps({
                "sin_techo_subida": True,
                "gatillo_salida_retroceso_pico_pct": RETROCESO_PICO_SALIDA_PCT,
                "tolerancia_cero_al_pct": ACTIVACION_TOLERANCIA_CERO_PCT,
                "perdida_maxima_pct": STOP_PERDIDA_MAX_PCT,
            }, ensure_ascii=False),
        }
    ])

    def _enriquecer(lista_raw: list) -> list:
        res = []
        for item in lista_raw:
            tk = item["ticker"]
            m = mapa_mercado.get(tk) or {}
            p = a_float(m.get("precio"), a_float(item.get("precio_ref"), 0.0))
            if p <= 0:
                continue
            copia = dict(item)
            copia["precio_actual"] = round(p, 8)
            copia["spread_pct"] = a_float(m.get("spread_pct"), 0.0)
            copia["var_24h"] = a_float(m.get("cambio_24h"), 0.0)
            copia["vol_usdt"] = a_float(m.get("vol_usdt"), 0.0)
            res.append(copia)
        return res

    rojas_jefe = _enriquecer(paquete_jefe.get("rojas") or [])
    verdes_jefe = _enriquecer(paquete_jefe.get("verdes") or [])

    prev_rojas = ((estado_previo or {}).get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    prev_verdes = ((estado_previo or {}).get("vineta_1_grupo_trader_verde") or {}).get("traders") or []

    traders_rojos = gestionar_traders_en_vivo(
        traders_previos=prev_rojas,
        candidatas_jefe=rojas_jefe,
        mapa_mercado=mapa_mercado,
        aprendizaje=aprendizaje,
        es_carril_rojo=True,
        ts_art=ts_art,
    )

    traders_verdes = gestionar_traders_en_vivo(
        traders_previos=prev_verdes,
        candidatas_jefe=verdes_jefe,
        mapa_mercado=mapa_mercado,
        aprendizaje=aprendizaje,
        es_carril_rojo=False,
        ts_art=ts_art,
    )

    actualizar_observacion_post_cierre(aprendizaje, mapa_mercado)

    radar_10 = [
        {
            "rank_cazador": idx,
            "ticker": c["ticker"],
            "symbol": c["symbol"],
            "estado_seguimiento": c["condicion_jefe"],
            "aprobada_jefe": True,
            "horizonte": c["horizonte"],
            "precio_actual": c["precio_actual"],
            "stop_loss": round(c["precio_actual"] * (1.0 - STOP_PERDIDA_MAX_PCT / 100.0), 8),
            "var_24h": c["var_24h"],
            "vol_usdt": c["vol_usdt"],
            "blindaje": c["score"],
        }
        for idx, c in enumerate(verdes_jefe[:10], 1)
    ]

    segunda_en_mira = [
        {
            "ticker": c["ticker"],
            "symbol": c["symbol"],
            "fase": "ROJO",
            "score": c["score"],
            "condicion_jefe": c["condicion_jefe"],
            "precio_actual": c["precio_actual"],
            "var_24h": c["var_24h"],
            "vol_usdt": c["vol_usdt"],
            "criterio_decision": c["origen_jefe"],
        }
        for c in rojas_jefe[:3]
    ]

    mesa_verdes = [
        {
            "rank": idx,
            "ticker": c["ticker"],
            "horizonte": c["horizonte"],
            "aprobada_jefe": True,
            "motivo_jefe": f"{c['condicion_jefe']} • {c['origen_jefe']}",
            "precio_ref": c["precio_actual"],
            "var_24h": c["var_24h"],
            "blindaje": c["score"],
        }
        for idx, c in enumerate(verdes_jefe[:10], 1)
    ]
    mesa_rojas = [
        {
            "rank": idx,
            "ticker": c["ticker"],
            "rama": "ROJO_JEFE",
            "fase": "ROJO",
            "score": c["score"],
            "aprobada_jefe": True,
            "motivo_jefe": f"{c['condicion_jefe']} • {c['origen_jefe']} (Sin techo subida | Salida -{RETROCESO_PICO_SALIDA_PCT:.2f}% pico)",
            "precio_ref": c["precio_actual"],
            "var_24h": c["var_24h"],
        }
        for idx, c in enumerate(rojas_jefe[:10], 1)
    ]

    deudas = aprendizaje.get("deuda_recuperacion_trader") or {}
    deuda_total = round(sum(a_float(v, 0.0) for v in deudas.values()), 2)
    pnl_cerrado = a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0)
    pnl_flotante = round(
        sum(a_float(t.get("pnl_vivo_usd"), 0.0) for t in traders_verdes)
        + sum(a_float(t.get("pnl_vivo_usd"), 0.0) for t in traders_rojos),
        2,
    )
    aprendizaje["pnl_flotante_vivo_usd"] = pnl_flotante
    pnl_neto_semana = round(pnl_cerrado + pnl_flotante, 2)
    faltante_meta = round(max(0.0, META_SEMANAL_USD - pnl_neto_semana + deuda_total), 2)

    habilitados = paquete_jefe.get("habilitados") or []
    sugerencia_ia = (
        f"Cadena activa ({len(habilitados)} monedas pre-gatillo/comprimidas). "
        f"Sin techo de subida; salida al retroceder -{RETROCESO_PICO_SALIDA_PCT:.2f}% desde máximo; pérdida máx <= -{STOP_PERDIDA_MAX_PCT:.1f}%."
    )

    return {
        "bot": "TRADER IA AUTÓNOMO BETA",
        "mercado": "BINANCE_SPOT",
        "version": VERSION_BOT,
        "actualizado_art": ts_art,
        "semana": sem_iso,
        "operacion_continua_sin_parar_en_meta": OPERACION_CONTINUA_SIN_PARAR_EN_META,
        "poll_vivo_segundos": POLL_VIVO_SEGUNDOS,
        "paquete_asistente_jefe": {
            "origen_matriz": origen_matriz,
            "origen_preexp": origen_preexp,
            "habilitados": habilitados,
            "descartadas": paquete_jefe.get("descartadas") or [],
        },
        "fuentes_vivo": {
            "modo": "CADENA_ASISTENTE_JEFE_TRADER_SALIDA_PICO",
            "override_matriz_central": origen_matriz,
            "override_pre_explosion": origen_preexp,
            "binance_live_ok": bool(mercado.get("live_ok")),
        },
        "monedas_ganadoras_vivo": mercado.get("ganadoras_vivo") or [],
        "vineta_1_grupo_trader_verde": {
            "traders_count": TRADERS_POR_GRUPO,
            "radar_10_cazador_tactico": radar_10,
            "traders": traders_verdes,
        },
        "vineta_2_grupo_trader_rojo": {
            "traders_count": TRADERS_POR_GRUPO,
            "deuda_recuperacion_activa_usd": deuda_total,
            "segunda_en_mira_rojas": segunda_en_mira,
            "traders": traders_rojos,
        },
        "vineta_3_mesa_limpia_jefe": {
            "verdes": mesa_verdes,
            "rojas": mesa_rojas,
        },
        "vineta_4_aprendizaje_y_calculadora": {
            "aprendizaje": aprendizaje,
            "calculadora_meta": {
                "capital_base_usd": CAPITAL_BASE_USD,
                "capital_por_trader_usd": ASIGNACION_USD_DEFAULT,
                "meta_semanal_usd": META_SEMANAL_USD,
                "dias_sprint": DIAS_SPRINT,
                "pnl_cerrado_sprint_usd": pnl_cerrado,
                "pnl_flotante_vivo_usd": pnl_flotante,
                "pnl_neto_semana_usd": pnl_neto_semana,
                "deuda_recuperacion_activa_usd": deuda_total,
                "faltante_para_meta_usd": faltante_meta,
                "meta_alcanzada": pnl_neto_semana >= META_SEMANAL_USD,
                "sigue_operando_tras_meta": OPERACION_CONTINUA_SIN_PARAR_EN_META,
                "sugerencia_principal_ia": sugerencia_ia,
            },
        },
        "vineta_5_ejecucion_pre_gatillo_y_ganancias": {
            "rol_trader": f"{VERSION_BOT} • Salida -0.30% desde máximo",
            "historial_cierres": aprendizaje.get("historial_cierres") or [],
            "operaciones_rojas": traders_rojos,
            "operaciones_verdes": traders_verdes,
        },
        "vineta_6_observacion_post_cierre": {
            "registros": aprendizaje.get("observacion_post_cierre") or [],
        },
        "vineta_7_bitacora_perdidas_ia": {
            "registros": aprendizaje.get("bitacora_perdidas_y_acciones") or [],
        },
        "vineta_8_historial_mejoras_ia": {
            "registros": aprendizaje.get("historial_mejoras_sistema") or [],
        },
    }


def _recolectar_tickers_espejo(estado_previo: dict, paquete_jefe: dict) -> list:
    tickers = list(paquete_jefe.get("habilitados") or [])
    for v_key in ("vineta_1_grupo_trader_verde", "vineta_2_grupo_trader_rojo"):
        for tr in ((estado_previo.get(v_key) or {}).get("traders") or []):
            tk = normalizar_ticker(tr.get("ticker"))
            if tk:
                tickers.append(tk)
    aprendizaje = ((estado_previo.get("vineta_4_aprendizaje_y_calculadora") or {}).get("aprendizaje") or {})
    for reg in (aprendizaje.get("observacion_post_cierre") or [])[:15]:
        tk = normalizar_ticker(reg.get("ticker"))
        if tk:
            tickers.append(tk)
    return list(dict.fromkeys(tickers))


def ejecutar_ciclo_trader_ia(session: requests.Session, ciclo: int = 1) -> tuple:
    estado_previo = {}
    ruta_previa = _buscar_archivo_local(ARCHIVO_SALIDA_TRADER)
    if ruta_previa:
        try:
            with open(ruta_previa, "r", encoding="utf-8") as f:
                d = json.load(f)
                if isinstance(d, dict):
                    estado_previo = d
        except Exception:
            estado_previo = {}

    datos_matriz, origen_matriz = cargar_fuente_espejo(MATRIZ_CENTRAL_FUENTES, session)
    datos_preexp, origen_preexp = cargar_fuente_espejo(PRE_EXPLOSION_FUENTES, session)

    paquete_jefe = recopilar_asistente_jefe(datos_matriz, datos_preexp)
    tickers_espejo = _recolectar_tickers_espejo(estado_previo, paquete_jefe)
    mercado = consultar_precios_espejo_binance(session, tickers_espejo)

    estado_nuevo = construir_estado_trader_ia(
        estado_previo=estado_previo,
        paquete_jefe=paquete_jefe,
        mercado=mercado,
        origen_matriz=origen_matriz,
        origen_preexp=origen_preexp,
    )
    escribir_json_atomico(ARCHIVO_SALIDA_TRADER, estado_nuevo)

    detalle_accion = (
        f"Cadena={len(paquete_jefe.get('habilitados') or [])} monedas; "
        f"espejo Binance={len(mercado.get('mapa') or {})}; "
        f"sin techo subida | salida -{RETROCESO_PICO_SALIDA_PCT:.2f}% pico | pérdida máx <= {STOP_PERDIDA_MAX_PCT:.1f}%."
    )
    reg_info = registrar_en_excel_y_csv(estado_nuevo, ciclo, detalle_accion, False)

    tg_ok = False
    if ENVIAR_TELEGRAM_CADA_CICLO:
        resumen_ciclo = formatear_resumen_operativo(estado_nuevo, ciclo, detalle_accion, False)
        tg_ok = enviar_telegram_si_configurado(
            session,
            resumen_ciclo,
            ruta_excel=reg_info.get("excel") or "",
            incluir_excel=ENVIAR_EXCEL_TELEGRAM,
        )
        reg_info = registrar_en_excel_y_csv(estado_nuevo, ciclo, detalle_accion, tg_ok)

    resumen = formatear_resumen_operativo(estado_nuevo, ciclo, detalle_accion, tg_ok)
    escribir_texto_atomico(ARCHIVO_REPORTE_TXT, resumen + "\n")
    return estado_nuevo, detalle_accion, tg_ok, reg_info


def main():
    _cont_env = os.getenv("TRADER_CONTINUO") or os.getenv("MODO_CONTINUO_VIVO") or "1"
    modo_continuo = _cont_env.strip().lower() in {"1", "true", "yes", "si"}
    max_ciclos = int(float(os.getenv("TRADER_MAX_CICLOS") or 0))
    duracion_max_s = DURACION_RAPIDA_SEGUNDOS
    inicio_mono = time.monotonic()
    session = requests.Session()
    session.headers.update({"User-Agent": f"TraderIASalidaPico/{VERSION_BOT}"})

    ciclo = 0
    ultimo_estado = None
    ultimo_detalle = ""
    ultimo_tg = False
    ultimo_reg = {}
    print(
        f"🟢 Iniciando {VERSION_BOT} (poll={POLL_VIVO_SEGUNDOS}s | continuo={modo_continuo} | "
        f"excel={ARCHIVO_EXCEL_REGISTRO})"
    )
    while True:
        ciclo += 1
        t0 = time.monotonic()
        try:
            est, det, tg_ok, reg_info = ejecutar_ciclo_trader_ia(session, ciclo=ciclo)
            ultimo_estado = est
            ultimo_detalle = det
            ultimo_tg = tg_ok
            ultimo_reg = reg_info
            f_info = est.get("fuentes_vivo") or {}
            print(
                f"[{est['actualizado_art']}] Ciclo #{ciclo} | {det} | "
                f"Excel fila #{reg_info.get('fila_excel')} | Live={f_info.get('binance_live_ok')}"
            )
        except Exception as e:
            print(f"⚠️ Error en ciclo #{ciclo}: {e}")

        transcurrido = time.monotonic() - inicio_mono
        if (
            not modo_continuo
            or (max_ciclos > 0 and ciclo >= max_ciclos)
            or (duracion_max_s > 0 and transcurrido >= duracion_max_s)
        ):
            if duracion_max_s > 0 and transcurrido >= duracion_max_s:
                print(f"⏱️ Ejecución rápida completada ({transcurrido:.1f}s / {duracion_max_s:.0f}s).")
            break

        restante = max(0.2, POLL_VIVO_SEGUNDOS - (time.monotonic() - t0))
        if duracion_max_s > 0:
            restante_rapida = max(0.0, duracion_max_s - (time.monotonic() - inicio_mono))
            if restante_rapida <= 0:
                print(f"⏱️ Ejecución rápida completada ({time.monotonic() - inicio_mono:.1f}s / {duracion_max_s:.0f}s).")
                break
            restante = min(restante, restante_rapida)
        time.sleep(restante)

    if ultimo_estado is not None:
        tg_final = ultimo_tg
        if not ENVIAR_TELEGRAM_CADA_CICLO:
            tg_final = enviar_telegram_si_configurado(
                session,
                formatear_resumen_operativo(ultimo_estado, ciclo, ultimo_detalle, False),
                ruta_excel=ultimo_reg.get("excel") or ARCHIVO_EXCEL_REGISTRO,
                incluir_excel=ENVIAR_EXCEL_TELEGRAM,
            )
        resumen_final = formatear_resumen_operativo(ultimo_estado, ciclo, ultimo_detalle, tg_final)
        escribir_texto_atomico(ARCHIVO_REPORTE_TXT, resumen_final + "\n")
        print("\n" + resumen_final)


if __name__ == "__main__":
    main()
