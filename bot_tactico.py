#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os
import re
import sys
import json
import time
import random
import html
import copy
import shutil
import zipfile
import logging
import subprocess
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import datetime, date, timezone, timedelta

# ==============================================================================
# AUTO-INSTALACIÓN BLINDADA DE DEPENDENCIAS (CON FALLBACK SIN CORTE)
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
log = logging.getLogger("bot_tactico")

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL Y VARIABLES DE ENTORNO
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (os.getenv("TOPIC_ID_TACTICO") or os.getenv("TOPIC_ID_CENTRAL") or "4").strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()
BASE_URL_NETLIFY = "https://gregarious-frangollo-0346c5.netlify.app"

HISTORIAL_FILE = "historial_perlas.json"
HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
MAESTRO_BASE_FILE = "CAZADOR_TACTICO_MAESTRO_UNIFICADO.xlsx"
PRECISION_V3_FILE = "CAZADOR_TACTICO_PRECISION_V3.xlsx"
EXCEL_TACTICO_FILE = "HISTORICO_CAZADOR_TACTICO.xlsx"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"

DIAS_SEGUIMIENTO = 20  # Ley 5: Ventana máxima de maduración en Verde (20 días)
MODELOS_GEMINI_TACTICO = ["gemini-2.5-flash", "gemini-2.5-flash-lite"]
MAX_BACKFILL_KLINES_POR_CICLO = 30

# ==============================================================================
# BENCHMARKS OFICIALES DE CONVERSIÓN A GANADORA (AUDITORÍA HISTÓRICA)
# ==============================================================================
BENCHMARK_CONVERSION = {
    "RECURRENCIA_3_MAS_ESCALADA": 69.8,  # Recurrencia >= 3 + Escalada de color
    "ESCALADA_COLOR_SI": 67.2,           # Escalada de color (Verde -> Amarillo/Rojo)
    "CONFLUENCIA_CAZADOR_PRE": 65.5,     # Presencia simultánea en Cazador + Pre-Explosión
    "SOLO_PRE_EXPLOSION": 47.3,          # Detectada únicamente en Pre-Explosión
    "VERDE_INICIAL_TODAS": 43.2,         # Universo bruto Verde inicial
    "SIN_ESCALADA_NO": 20.6,             # Monedas estancadas sin escalar color
    "APARICION_SOLA_1": 6.5,             # Señal aislada de 1 sola aparición
}

# ==============================================================================
# PARÁMETROS OFICIALES DE LAS 6 LEYES (CALIBRADOS CON AUDITORÍA HISTÓRICA)
# ==============================================================================
LEYES_CONFIG = {
    # Ley 1: Filtro de Origen, Anti-Caída Libre y Anti-Falso Verde
    "CAIDA_24H_MAX_PCT": -4.0,           # Bloquea caídas abiertas en 24h
    "DD_MAX_VERDE_PCT": -3.5,            # Falso verde si cae primero <= -3.5%
    "DD_INVALIDACION_PCT": -7.0,         # Caída libre / ruptura fuerte (stop calibrado)
    "SUBIDA_MIN_LATERAL_PCT": 4.0,       # Evitar laterales muertos (< +4%)
    "RECURRENCIA_MIN_PASE": 3,           # Ley 1 & 3: >= 3 apariciones + escalada (69.8% conv.)
    "DIST_MIN_1D_MIN_PCT": 2.0,          # Debe tener piso confirmado (> +2% sobre mínimo 1d)
    "POS_RANGO_1D_MAX_VERDE": 65.0,      # No entrar extendido en techo (<= 65%)

    # Ley 2 & 3: Modos Operativos y Triple Validación Rojo
    "POS_RANGO_MIN_ROJO": 45.0,          # Compresión avanzada lista para romper
    "POS_RANGO_MAX_ROJO": 88.0,          # Evitar vela agotada tras pico
    "MAX_AVANCE_ENTRADA_ROJO_PCT": 9.0,  # Anti-FOMO: no graduar a disparo inmediato si ya subió > +9%
    "TOP_IA_PRESELECCION": 10,           # Paso 1 Modo 1: Asistente IA -> Top 10
    "TOP_FINAL_VERDE": 5,                # Paso 2 Modo 1: Segundo filtro -> Top 5 enfocadas
    "CUPO_MAX_MODO2": 3,                 # Cupo máximo diario en Modo 2 (Rojo comprimido)

    # Ley 4 & 5: Ventanas Temporales y Rotación
    "VENTANA_VERDE_MAX_DIAS": 20,        # Maduración máxima en Verde (20 días)
    "VENTANA_AMARILLO_RECIENTE_DIAS": 4  # Prioridad A Semanal si escaló en <= 4 días
}

STABLE_FIAT_WRAPPED = {
    'USDT', 'USDC', 'FDUSD', 'DAI', 'TUSD', 'USDP', 'EUR', 'BUSD', 'USD1', 'AEUR', 'EURI', 'USDE',
    'RLUSD', 'RWUSD', 'XUSD', 'BFUSD', 'U', 'USDG', 'USDS', 'PYUSD', 'PAXG', 'XAUT', 'GBP', 'TRY', 'BRL', 'ARS',
    'WBTC', 'WETH', 'WBETH', 'BNSOL', 'STETH', 'CBETH'
}

EXCL_RADAR = STABLE_FIAT_WRAPPED | {
    'BTC', 'ETH', 'SOL', 'ADA', 'XRP', 'DOGE', 'TRX', 'SHIB', 'AVAX', 'LINK', 'BNB', 'DOT', 'NEAR', 'SUI', 'PEPE',
    'UNI', 'HBAR', 'FIL', 'XLM', 'ATOM', 'ICP', 'AAVE', 'LTC', 'BCH', 'ETC', 'APT', 'ARB', 'OP', 'INJ', 'RENDER',
    'TON', 'SEI', 'TIA', 'STX', 'IMX', 'VET', 'ALGO', 'GRT', 'THETA', 'FTM', 'RUNE', 'MKR', 'LDO', 'QNT',
    'KAS', 'TAO', 'FET', 'WIF', 'BONK', 'FLOKI', 'ENA', 'WLD', 'ONDO', 'JUP', 'PYTH', 'STRK', 'ZK', 'EIGEN'
}

_CACHE_TECNICO_CICLO = {}


def es_moneda_excluida(ticker: str) -> bool:
    tk = str(ticker or "").strip().upper()
    if tk.endswith("USDT"):
        tk = tk[:-4]
    if not tk or tk in EXCL_RADAR:
        return True
    if tk.endswith(("USD", "EUR")) and len(tk) <= 6:
        return True
    return False


# ==============================================================================
# 2. UTILIDADES DE TIEMPO, PARSEO Y FORMATEO
# ==============================================================================
def ahora_art():
    return datetime.now(TZ_ART)


def _parsear_fecha_excel(val):
    """Convierte cadenas 'YYYY-MM-DD', 'DD/MM/YYYY' o datetime en objetos datetime.date reales."""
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


def formatear_precio(p):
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
# 3. MOTOR DE CLASIFICACIÓN, SIMILITUD TEMPORAL Y CONFLUENCIA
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
        return {
            "dias_estimados": d,
            "ventana_dias": "0-2 días",
            "etiqueta_tiempo": f"⚡ Inminente (0-2d • ~{d:.1f}d)",
            "uso_operativo": "ROJO_DISPARO_INMEDIATO" if etapa >= 2 else "ACELERACION_CORTA_2D",
        }
    if d <= 4.2:
        return {
            "dias_estimados": d,
            "ventana_dias": "2-4 días",
            "etiqueta_tiempo": f"🎯 Corto Plazo (2-4d • ~{d:.1f}d)",
            "uso_operativo": "ROJO_COMPRIMIDO_2_4D" if etapa == 3 else "PRIORIDAD_SEMANAL_2_4D",
        }
    if d <= 6.2:
        return {
            "dias_estimados": d,
            "ventana_dias": "4-6 días",
            "etiqueta_tiempo": f"📅 Semanal (4-6d • ~{d:.1f}d)",
            "uso_operativo": "PROGRAMAR_SEMANA_VERDE_4_6D",
        }
    if d <= 8.2:
        return {
            "dias_estimados": d,
            "ventana_dias": "6-8 días",
            "etiqueta_tiempo": f"🗓️ Semanal+ (6-8d • ~{d:.1f}d)",
            "uso_operativo": "PROGRAMAR_SEMANA_VERDE_6_8D",
        }
    return {
        "dias_estimados": d,
        "ventana_dias": "8-10+ días",
        "etiqueta_tiempo": f"⏳ Maduración Lenta (8-10d+ • ~{d:.1f}d)",
        "uso_operativo": "SIEMBRA_MADURACION_8_10D",
    }


def estimar_ventana_tiempo_similitud(
    hist_comp: dict,
    tec: dict,
    stats_rep: dict,
    etapa: int = 1,
    dias_maduracion_actual: int = 0,
) -> dict:
    est_actual = str(tec.get("estructura_1d") or "").lower()
    pr_actual = float(tec.get("pos_rango_pct", 50.0))
    rep_actual = int(stats_rep.get("rep_efectiva", 1))
    conf_actual = bool(stats_rep.get("en_confluencia", False))

    muestras_dias = []
    for reg in (hist_comp or {}).values():
        max_g = float(reg.get("max_gain_pct") or 0.0)
        if max_g < 6.0:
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

        for _ in range(peso):
            muestras_dias.append(dias_reg)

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


def cargar_mapa_pre_explosion():
    mapa_pre = {}
    if not os.path.exists(HISTORIAL_GANADORAS_FILE):
        return mapa_pre
    try:
        with open(HISTORIAL_GANADORAS_FILE, 'r', encoding='utf-8') as f:
            dg = json.load(f)
        if not isinstance(dg, dict):
            return mapa_pre

        for sym, info in (dg.get("registro_verdes") or {}).items():
            tk = str(info.get("ticker") or (sym[:-4] if sym.endswith("USDT") else sym)).strip().upper()
            if not tk or es_moneda_excluida(tk):
                continue
            origen = str(info.get("origen") or "").upper()
            estado = str(info.get("estado") or "").upper()
            es_oro = bool(info.get("es_oro", False))
            mapa_pre[tk] = {
                "en_pre_explosion": True,
                "es_oro": es_oro,
                "origen": origen or "PRE_EXPLOSION",
                "estado": estado or "PENDIENTE",
                "fecha_verde": str(info.get("fecha_verde") or "")[:10],
                "subida_real_pct": float(info.get("subida_real_pct") or 0.0),
            }

        for fecha_d, lista_d in (dg.get("dias") or {}).items():
            if not isinstance(lista_d, list):
                continue
            for item in lista_d:
                tk = str(item.get("ticker") or item.get("base") or "").strip().upper()
                if not tk or es_moneda_excluida(tk):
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
# 4. GESTIÓN DE ESTADO Y MEMORIA HISTÓRICA
# ==============================================================================
def cargar_historial():
    hoy = ahora_art().strftime('%Y-%m-%d')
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
        "historial_completo": {}
    }
    if os.path.exists(HISTORIAL_FILE):
        try:
            with open(HISTORIAL_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)

            base["ultimo_envio_excel"] = data.get("ultimo_envio_excel", "")
            raw_hist_comp = data.get("historial_completo")
            hist_comp_limpio = {}
            if isinstance(raw_hist_comp, dict):
                for k, v in raw_hist_comp.items():
                    tk = str(v.get("ticker") or v.get("symbol") or k.split("_")[0]).strip().upper()
                    if not es_moneda_excluida(tk):
                        hist_comp_limpio[k] = v
            base["historial_completo"] = hist_comp_limpio

            raw_posta = data.get("posta") or data.get("secuencia") or data.get("seguimiento_verde") or {}
            posta_limpia = {}
            for sym, info in raw_posta.items():
                if es_moneda_excluida(sym):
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
                if es_moneda_excluida(sym):
                    continue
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


def guardar_historial(historial):
    try:
        with open(HISTORIAL_FILE, 'w', encoding='utf-8') as f:
            json.dump(historial, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error guardando historial: {e}")


# ==============================================================================
# 5. MOTOR DE LAS 6 LEYES, FILTROS Y CONEXIÓN BINANCE
# ==============================================================================
def evaluar_salud_entrada_verde(mkt, tec):
    chg_24h = float(mkt.get("cambio_f", 0.0))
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


def auditar_historial_profundo_amarillo(hist_comp, ticker, tec, var_seq, stats_rep):
    t_up = str(ticker).strip().upper()
    falsos_previos = 0
    invalidaciones = 0
    laterales_muertos = 0
    rebotes_reales = 0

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
        return False, "FALSO_VERDE_DESCARTADO", f"Cayó primero en secuencia ({var_seq:+.2f}% <= {LEYES_CONFIG['DD_MAX_VERDE_PCT']}%)"
    if falsos_previos >= 2 and rebotes_reales == 0:
        return False, "FALSO_VERDE_DESCARTADO", f"Reincidente en Falsos Verdes ({falsos_previos} caídas sin rebote)"
    if laterales_muertos >= 3 and rebotes_reales == 0 and not stats_rep.get("en_confluencia"):
        return False, "FALSO_VERDE_DESCARTADO", f"Lateral muerto histórico ({laterales_muertos} ciclos < +4%)"
    if tec.get("estructura_1d") == "Caída Libre 1d":
        return False, "FALSO_VERDE_DESCARTADO", "Estructura 1D en Caída Libre"

    razon_ok = (
        f"Potencial Verde Confirmado (Wins hist: {rebotes_reales} | "
        f"Rep: {stats_rep.get('rep_efectiva', 1)} | {tec.get('estructura_1d', '1d')})"
    )
    return True, "POTENCIAL_VERDE_CONFIRMADO", razon_ok


def obtener_stats_recurrencia_coin(hist_comp, ticker, fecha_hoy_iso=None, mapa_pre=None, escalada_activa=False, es_verde_limpio=False):
    t_up = str(ticker).strip().upper()
    total_rep = 0
    veces_roja = 0
    veces_amarilla = 0
    veces_win = 0
    tiene_invalidation = False
    ya_contada_hoy = False

    for reg in (hist_comp or {}).values():
        tk = str(reg.get("ticker") or "").strip().upper()
        if tk != t_up:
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
    escalo_roja = (veces_roja >= 1)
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
        "escalo_roja": escalo_roja,
        "en_confluencia": en_confluencia,
        "es_oro_pre": bool(info_pre.get("es_oro", False)),
        "tiene_invalidation": tiene_invalidation,
        "prob_historica_segmento": eval_prio["probabilidad_est"],
        "accion_prioridad": eval_prio["accion"],
        "prioridad_rank": eval_prio["prioridad_rank"],
        "motivo_prioridad": eval_prio["motivo"],
    }


def calcular_score_similitud_ley6(tec, stats_rep, dias_activa=0, escalo_activa=False):
    score = 0.0
    rep = stats_rep.get("rep_efectiva", 1)
    escalo = escalo_activa or stats_rep.get("escalo_color", False)
    escalo_roja = escalo_activa or stats_rep.get("escalo_roja", False)
    en_confluencia = stats_rep.get("en_confluencia", False)
    wins = stats_rep.get("veces_win", 0)

    score += min(rep, 5) * 4.0
    if rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]:
        score += 6.0

    if escalo_roja:
        score += 24.0
    elif escalo:
        score += 16.0

    if en_confluencia:
        score += 12.0

    score += min(wins, 4) * 3.0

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


def clasificar_modo_operativo_leyes(etapa, tec, stats_rep, info_posta=None, hoy_date=None):
    info_posta = info_posta or {}
    hoy_date = hoy_date or ahora_art().date()
    rep = stats_rep.get("rep_efectiva", 1)
    escalo = stats_rep.get("escalo_color", False) or (etapa >= 2)
    en_conf = stats_rep.get("en_confluencia", False)
    pr = float(tec.get("pos_rango_pct", 50.0))

    f_ini = _parsear_fecha_excel(info_posta.get("fecha_iso", hoy_date.strftime('%Y-%m-%d')))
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
        if cumple_ley3:
            return "MODO_2_ROJO_CONFLUENCIA" if en_conf else "MODO_2_ROJO_COMPRIMIDO", dias_mad
        return "ROJO_RETENIDO_FILTRO_LEY3", dias_mad

    if etapa == 2:
        f_chg = _parsear_fecha_excel(info_posta.get("fecha_cambio_iso", hoy_date.strftime('%Y-%m-%d')))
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
    if es_moneda_excluida(base):
        return
    hoy_iso = ahora_art().strftime('%Y-%m-%d')
    ts_now = ahora_art().strftime('%Y-%m-%d %H:%M')
    data_g = {
        "ultima_actualizacion": ts_now,
        "dias": {},
        "ultimo_reporte_semanal": "",
        "registro_verdes": {}
    }
    if os.path.exists(HISTORIAL_GANADORAS_FILE):
        try:
            with open(HISTORIAL_GANADORAS_FILE, 'r', encoding='utf-8') as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                data_g = loaded
        except Exception:
            pass

    reg = data_g.setdefault("registro_verdes", {})
    if sym not in reg:
        reg[sym] = {
            "symbol": sym,
            "ticker": base,
            "fecha_verde": hoy_iso,
            "ts_verde": ts_now,
            "precio_verde": float(p_act),
            "es_oro": False,
            "origen": "CAZADOR_TACTICO_PRIORIDAD_IA",
            "estado": "PENDIENTE",
            "cumple_ley1": True,
            "recurrencia_cazador": int(rep_hist),
            "ventana_tiempo_est": ventana_tiempo,
            "dias_subida_est": float(dias_est),
            "score_ley6": float(score_ley6),
            "conv_historica_pct": float(conv_est),
            "motivo_pase_etapa1": motivo[:160],
            "fecha_ganadora": "",
            "precio_ganadora": 0.0,
            "subida_real_pct": 0.0,
            "subida_24h_dia_pct": 0.0,
            "dias_demora": None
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
        with open(HISTORIAL_GANADORAS_FILE, 'w', encoding='utf-8') as f:
            json.dump(data_g, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error inyectando en {HISTORIAL_GANADORAS_FILE}: {e}")


def crear_sesion_binance():
    s = requests.Session()
    s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json", "Cache-Control": "no-cache"})
    return s


def obtener_datos_binance(session):
    _CACHE_TECNICO_CICLO.clear()
    activos, tickers = set(), []
    for url in ["https://api.binance.com/api/v3/exchangeInfo", "https://data-api.binance.vision/api/v3/exchangeInfo"]:
        try:
            r = session.get(url, timeout=12)
            if r.status_code == 200:
                activos = {
                    s['symbol'] for s in r.json().get('symbols', [])
                    if s.get('status') == 'TRADING' and s.get('isSpotTradingAllowed', True) and s.get('quoteAsset') == 'USDT'
                }
                if activos:
                    break
        except Exception:
            continue
    for url in ["https://api.binance.com/api/v3/ticker/24hr", "https://data-api.binance.vision/api/v3/ticker/24hr"]:
        try:
            r = session.get(url, timeout=15)
            if r.status_code == 200 and isinstance(r.json(), list) and r.json():
                tickers = r.json()
                break
        except Exception:
            continue
    return activos, tickers


def calcular_ema(vals, p):
    if not vals:
        return 0.0
    k = 2 / (p + 1)
    ema = vals[0]
    for v in vals[1:]:
        ema = (v * k) + (ema * (1 - k))
    return ema


def calcular_rsi(cierres, p=14):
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


def auditar_order_book_tactico(session, symbol):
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


def analizar_historia_y_tecnico(session, symbol):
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
                    "vela_agotada": vela_agotada
                }
                _CACHE_TECNICO_CICLO[symbol] = res_tec
                return dict(res_tec)
        except Exception:
            continue
    return {"ok": False, "probabilidad_pct": 0}


# ==============================================================================
# 6. CERTIFICADOR IA, POSTA DE COLORES Y CONSOLIDACIÓN HISTÓRICA
# ==============================================================================
def certificar_graduacion_ia(session, sym, base, tec, var_seq, stats_rep=None, info_tiempo=None):
    if tec.get("estructura_1d") == "Caída Libre 1d" or var_seq < LEYES_CONFIG["DD_MAX_VERDE_PCT"]:
        return False, 30, "Bloqueada Ley 1: Caída libre / retroceso abierto sin piso"

    if tec.get("vela_agotada") or var_seq > LEYES_CONFIG["MAX_AVANCE_ENTRADA_ROJO_PCT"]:
        return False, 35, f"Bloqueada Ley 3: Extendida / FOMO ({var_seq:+.2f}%)"

    ob = auditar_order_book_tactico(session, sym)
    if not ob.get("sano", True) or not tec.get("fib_sano", True):
        return False, 45, f"Bloqueada por blindaje (OB ratio {ob['ratio_ba']}x, {tec.get('fib_tag', '')})"

    rep_ef = (stats_rep or {}).get("rep_efectiva", 1)
    en_conf = (stats_rep or {}).get("en_confluencia", False)
    v_tiempo = (info_tiempo or {}).get("etiqueta_tiempo", "2-4 días")
    blindaje = min(98, int(
        tec["probabilidad_pct"]
        + (8 if ob["ratio_ba"] >= 1.1 else 0)
        + (5 if rep_ef >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] else 0)
        + (4 if en_conf else 0)
    ))
    conf_lbl = f" + Confluencia ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)" if en_conf else ""
    nota_cert = f"Confirmada Rojo ({tec.get('fib_tag', '')} | OB {ob['ratio_ba']}x | Rep {rep_ef}{conf_lbl} | Ventana: {v_tiempo})"

    if GEMINI_API_KEY and genai is not None:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            prompt = (
                "Eres el Gestor Certificador IA de Etapa 1 (Cazador Táctico) en Binance Spot bajo las 6 Leyes de Trading. "
                f"Benchmark real: Rep>=3 + Escalada = {BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}% conv. | "
                f"Confluencia = {BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}% conv. "
                "Una moneda que ya superó el filtro profundo de historial en Amarillo busca confirmación real en ROJO (⭐⭐⭐). "
                "Evalúa si hay compresión real y liquidez segura (rechaza caída libre, vela agotada o FOMO > +9%):\n"
                f"Moneda: {base} | Avance secuencia: {var_seq:+.2f}% | Recurrencia: {rep_ef} | Confluencia Pre-Exp: {'SI' if en_conf else 'NO'} | "
                f"Ventana Similitud: {v_tiempo} | Probabilidad: {tec['probabilidad_pct']}% | Estructura: {tec['estructura_1d']} | "
                f"Rango 1d: {tec.get('pos_rango_pct', 50)}% | {tec.get('fib_tag', '')} | RSI 1h: {tec['rsi_1h']} | "
                f"Vol 1h: x{tec['vol_surge']} | Order Book Bids/Asks: {ob['ratio_ba']}x (Spread {ob['spread_pct']}%)\n\n"
                'Responde SOLO en JSON válido: {"aprobar":true,"blindaje_pct":84,"motivo":"resumen técnico corto de 1 línea"}'
            )
            for mod in MODELOS_GEMINI_TACTICO:
                try:
                    res = client.models.generate_content(model=mod, contents=prompt)
                    if res and res.text:
                        raw = res.text.strip()
                        if "{" in raw and "}" in raw:
                            raw = raw[raw.find("{"):raw.rfind("}") + 1]
                        d = json.loads(raw)
                        aprobar = bool(d.get("aprobar", True))
                        blindaje = int(d.get("blindaje_pct", blindaje))
                        if d.get("motivo"):
                            nota_cert = str(d["motivo"])[:125]
                        return aprobar, blindaje, nota_cert
                except Exception:
                    continue
        except Exception:
            pass

    return True, blindaje, nota_cert


def gemini_destacar_verdes(candidatos):
    if not candidatos:
        return {}, "Sin monedas limpias en Verde en este ciclo."

    top10 = sorted(
        candidatos,
        key=lambda x: (
            x.get("prioridad_rank", 0),
            x.get("score_ley6", 0),
            x.get("en_confluencia", False),
            x.get("rep_efectiva", 1) >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"],
            x.get("probabilidad_pct", 0)
        ),
        reverse=True
    )[:LEYES_CONFIG["TOP_IA_PRESELECCION"]]

    defecto = {
        x["base"]: (
            f"Destacada 1⭐ [{x.get('accion_prioridad', 'OBSERVAR')} {x.get('prob_historica_segmento', 43.2)}%] "
            f"({x['estructura_1d']}, Rep {x.get('rep_efectiva', 1)}, Ventana: {x.get('ventana_dias', '4-6 días')})."
        )
        for x in top10[:2]
    }
    dictamen = (
        f"Flujo 4 Fases + Similitud Temporal: Rep>=3+Escalada ({BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}%) | "
        f"Confluencia ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)."
    )

    if not GEMINI_API_KEY or genai is None:
        return defecto, dictamen

    try:
        client = genai.Client(api_key=GEMINI_API_KEY)
        lineas = "\n".join([
            f"- {x['base']}: accion={x.get('accion_prioridad', 'OBSERVAR')}, convHist={x.get('prob_historica_segmento', 43.2)}%, "
            f"scoreLey6={x.get('score_ley6', 0)}, ventanaTiempo={x.get('ventana_dias', '4-6 días')}, prob={x['probabilidad_pct']}%, "
            f"rep={x.get('rep_efectiva', 1)}, confluenciaPreExp={'SI' if x.get('en_confluencia') else 'NO'}, "
            f"1d={x['estructura_1d']} ({x.get('fib_tag', '')}), vol1d=x{x['vol_1d_ratio']}, vol1h=x{x['vol_surge']}, 1h={x['var_1h']:+.2f}%, RSI={x['rsi_1h']}"
            for x in top10
        ])
        prompt = (
            "Sos un analista cuantitativo buscando altcoins fuera del radar masivo bajo las 6 Leyes de Trading Spot. "
            "De este Top 10 ya filtrado en VERDE, marcá con 1 estrella (hasta 2 monedas) las que tengan mayor similitud "
            "con ganadoras históricas (acumulación en base, sin caída libre, recurrencia >=3, confluencia y ventana semanal clara) para iniciar la posta.\n"
            f"Top 10 Monedas Verdes Limpias:\n{lineas}\n\n"
            'Responde SOLO JSON válido: {"destacadas_verde":[{"symbol":"S1","motivo":"..."}],"dictamen":"..."}'
        )
        for mod in MODELOS_GEMINI_TACTICO:
            try:
                res = client.models.generate_content(model=mod, contents=prompt)
                if res and getattr(res, "text", None):
                    raw = res.text.strip()
                    if "{" in raw and "}" in raw:
                        raw = raw[raw.find("{"):raw.rfind("}") + 1]
                    data = json.loads(raw)
                    mapa = {x["base"]: x for x in top10}
                    picks = {}
                    for d in (data.get("destacadas_verde") or [])[:2]:
                        s = str(d.get("symbol", "")).strip().upper()
                        m = str(d.get("motivo", "")).strip()
                        if s in mapa:
                            picks[s] = (m or defecto.get(s) or "Destacada por Gemini (1⭐)")[:95]
                    if picks:
                        return picks, str(data.get("dictamen") or dictamen)[:140]
            except Exception:
                continue
    except Exception as e:
        log.warning(f"Fallback Gemini: {e}")
    return defecto, dictamen


def pasa_filtro_amarillo(tec, var_seq):
    return (
        -2.5 <= var_seq <= 8.0
        and tec.get("estructura_1d") != "Caída Libre 1d"
        and tec["rsi_1h"] <= 70.0
        and (
            tec["probabilidad_pct"] >= 52
            or tec["vol_surge"] >= 1.20
            or tec["vol_1d_ratio"] >= 1.15
            or tec["var_1h"] >= 0.30
        )
    )


def pasa_filtro_rojo(tec, var_seq, en_confluencia=False):
    pr = float(tec.get("pos_rango_pct", 50.0))
    en_rango_comprimido = (LEYES_CONFIG["POS_RANGO_MIN_ROJO"] <= pr <= LEYES_CONFIG["POS_RANGO_MAX_ROJO"]) or en_confluencia
    return (
        -0.8 <= var_seq <= LEYES_CONFIG["MAX_AVANCE_ENTRADA_ROJO_PCT"]
        and tec.get("estructura_1d") != "Caída Libre 1d"
        and not tec.get("vela_agotada", False)
        and en_rango_comprimido
        and tec["rsi_1h"] <= 73.0
        and tec["probabilidad_pct"] >= 68
        and (tec["vol_surge"] >= 1.15 or tec["vol_1d_ratio"] >= 1.15)
    )


def ejecutar_posta_colores(session, tickers, activos, historial, mapa_pre=None):
    mapa_pre = mapa_pre or {}
    menc = historial.get("mencionadas", {})
    for sym in list(menc.keys()):
        menc[sym] -= 1
        if menc[sym] <= 0:
            del menc[sym]

    hist_comp = historial.get("historial_completo", {})
    mapa = {}
    cand = []
    for t in tickers:
        sym = t.get('symbol', '')
        if not sym.endswith('USDT') or sym not in activos:
            continue
        base = sym[:-4]
        if es_moneda_excluida(base) or not re.match(r'^[A-Z0-9]+$', base) or base.endswith('B') or any(x in base for x in ['UP', 'DOWN', 'BULL', 'BEAR']):
            continue
        try:
            p, chg, vol, hi, lo = float(t['lastPrice']), float(t['priceChangePercent']), float(t['quoteVolume']), float(t['highPrice']), float(t['lowPrice'])
            if p <= 0:
                continue
            b24 = (p / (1.0 + (chg / 100.0))) if chg > -99.9 else float(t.get('openPrice', p))
            pres = (vol / 1_000_000) / max(((hi - lo) / p) * 100, 1.0)
            it = {'symbol': sym, 'base': base, 'base_24h_f': b24, 'precio_f': p, 'cambio_f': chg, 'vol_f': vol, 'high_f': hi, 'low_f': lo, 'presion': pres}
            mapa[sym] = it
            if sym not in menc and (0.000001 <= p < 5.00 and 600_000 <= vol <= 25_000_000 and -3.0 <= chg <= 6.5):
                cand.append(it)
        except Exception:
            continue

    posta = historial.get("posta", {})
    verdes_hoy = set(historial.get("verdes_hoy", []))
    hoy_dt = ahora_art().date()
    hoy_iso, hoy_corta = hoy_dt.strftime('%Y-%m-%d'), ahora_art().strftime('%d/%m')
    alertas = []

    for sym in list(posta.keys()):
        if es_moneda_excluida(sym):
            del posta[sym]
            continue
        info = posta[sym]
        mkt = mapa.get(sym)
        if not mkt:
            continue
        tec = analizar_historia_y_tecnico(session, sym)
        if not tec["ok"]:
            continue

        p_act = float(mkt["precio_f"])
        p_ini = float(info.get("precio_inicio", p_act))
        var_seq = ((p_act - p_ini) / p_ini) * 100 if p_ini > 0 else 0.0

        f_det = _parsear_fecha_excel(info.get("fecha_iso", hoy_iso))
        dias_mad = max(0, (hoy_dt - f_det).days)

        etapa_prev = int(info.get("etapa", 1))
        if (
            var_seq <= LEYES_CONFIG["DD_INVALIDACION_PCT"]
            or tec.get("estructura_1d") == "Caída Libre 1d"
            or (etapa_prev == 3 and var_seq >= 14.0)
            or (etapa_prev < 3 and dias_mad > LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"])
        ):
            del posta[sym]
            continue

        etapa_nueva = etapa_prev
        motivo_etapa = info.get("motivo", "")
        stats_rep = obtener_stats_recurrencia_coin(
            hist_comp, sym[:-4], hoy_iso, mapa_pre,
            escalada_activa=(etapa_prev >= 2), es_verde_limpio=True
        )
        rep_tot = stats_rep["rep_efectiva"]
        en_conf = stats_rep["en_confluencia"]
        info_tiempo = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=etapa_prev, dias_maduracion_actual=dias_mad)

        if etapa_prev == 1:
            if pasa_filtro_amarillo(tec, var_seq):
                es_pot_real, dictamen_f1, razon_f1 = auditar_historial_profundo_amarillo(
                    hist_comp, sym[:-4], tec, var_seq, stats_rep
                )
                if not es_pot_real:
                    del posta[sym]
                    continue

                etapa_nueva = 2
                info["fecha_cambio_iso"] = hoy_iso
                info["dictamen_filtro1_amarillo"] = dictamen_f1
                stats_rep = obtener_stats_recurrencia_coin(
                    hist_comp, sym[:-4], hoy_iso, mapa_pre,
                    escalada_activa=True, es_verde_limpio=True
                )
                info_tiempo = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=2, dias_maduracion_actual=dias_mad)
                motivo_etapa = (
                    f"Amarillo (2⭐⭐) • {dictamen_f1} [{stats_rep['accion_prioridad']} {stats_rep['prob_historica_segmento']}%] "
                    f"| Ventana: {info_tiempo['etiqueta_tiempo']} | {razon_f1}."
                )
                if not info.get("alerta_a2", False):
                    info["alerta_a2"] = True
                    alertas.append({
                        "base": sym[:-4], "etapa": 2, "prob": tec["probabilidad_pct"],
                        "fecha_corta": info.get("fecha_corta", hoy_corta),
                        "p_ini": p_ini, "p_act": p_act, "var_seq": var_seq,
                        "mkt": mkt, "tec": tec, "motivo": motivo_etapa,
                        "rep": rep_tot, "en_confluencia": en_conf,
                        "accion_prioridad": stats_rep["accion_prioridad"],
                        "prob_conv_est": stats_rep["prob_historica_segmento"],
                        "ventana_tiempo": info_tiempo["etiqueta_tiempo"],
                        "uso_operativo": info_tiempo["uso_operativo"],
                    })

        elif etapa_prev == 2:
            es_pot_real, dictamen_f1, razon_f1 = auditar_historial_profundo_amarillo(
                hist_comp, sym[:-4], tec, var_seq, stats_rep
            )
            if not es_pot_real:
                del posta[sym]
                continue

            info["dictamen_filtro1_amarillo"] = dictamen_f1
            if pasa_filtro_rojo(tec, var_seq, en_confluencia=en_conf):
                info_tiempo_r = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=3, dias_maduracion_actual=dias_mad)
                aprobada_ia, blindaje_e1, nota_e1 = certificar_graduacion_ia(
                    session, sym, sym[:-4], tec, var_seq, stats_rep, info_tiempo_r
                )
                if aprobada_ia:
                    etapa_nueva = 3
                    info["fecha_cambio_iso"] = hoy_iso
                    info["certificada_etapa1"] = True
                    info["blindaje_etapa1"] = blindaje_e1
                    stats_rep = obtener_stats_recurrencia_coin(
                        hist_comp, sym[:-4], hoy_iso, mapa_pre,
                        escalada_activa=True, es_verde_limpio=True
                    )
                    info_tiempo = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=3, dias_maduracion_actual=dias_mad)
                    motivo_etapa = (
                        f"🛡️ Confirmada Rojo (3⭐⭐⭐ • {blindaje_e1}%) [{stats_rep['accion_prioridad']} {stats_rep['prob_historica_segmento']}%] "
                        f"| {info_tiempo['etiqueta_tiempo']}: {nota_e1}"
                    )
                    if not info.get("alerta_a3", False):
                        info["alerta_a3"] = True
                        alertas.append({
                            "base": sym[:-4], "etapa": 3, "prob": blindaje_e1,
                            "fecha_corta": info.get("fecha_corta", hoy_corta),
                            "p_ini": p_ini, "p_act": p_act, "var_seq": var_seq,
                            "mkt": mkt, "tec": tec, "motivo": motivo_etapa,
                            "rep": rep_tot, "en_confluencia": en_conf,
                            "accion_prioridad": stats_rep["accion_prioridad"],
                            "prob_conv_est": stats_rep["prob_historica_segmento"],
                            "ventana_tiempo": info_tiempo["etiqueta_tiempo"],
                            "uso_operativo": info_tiempo["uso_operativo"],
                        })
                else:
                    motivo_etapa = f"⏳ Retenida en Amarillo por Certificador IA: {nota_e1}"

        if etapa_nueva == 3:
            verdes_hoy.add(sym)

        modo_op, dias_mad = clasificar_modo_operativo_leyes(etapa_nueva, tec, stats_rep, info, hoy_dt)
        score_l6 = calcular_score_similitud_ley6(tec, stats_rep, dias_mad, escalo_activa=(etapa_nueva >= 2))
        info_tiempo = estimar_ventana_tiempo_similitud(hist_comp, tec, stats_rep, etapa=etapa_nueva, dias_maduracion_actual=dias_mad)

        info.update({
            "etapa": etapa_nueva,
            "paso": etapa_nueva,
            "estrellas": etapa_nueva,
            "prob_actual": tec["probabilidad_pct"],
            "precio_actual": p_act,
            "var_seq": round(var_seq, 2),
            "motivo": motivo_etapa,
            "tec": tec,
            "rep_efectiva": rep_tot,
            "en_confluencia": en_conf,
            "tiene_invalidation": stats_rep["tiene_invalidation"],
            "modo_leyes": modo_op,
            "score_ley6": score_l6,
            "dias_maduracion": dias_mad,
            "accion_prioridad": stats_rep["accion_prioridad"],
            "prioridad_rank": stats_rep["prioridad_rank"],
            "prob_conv_est": stats_rep["prob_historica_segmento"],
            "dias_estimados": info_tiempo["dias_estimados"],
            "ventana_dias": info_tiempo["ventana_dias"],
            "etiqueta_tiempo": info_tiempo["etiqueta_tiempo"],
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

        sana, motivo_salud = evaluar_salud_entrada_verde(it, tec)
        if not sana:
            continue

        st_rep = obtener_stats_recurrencia_coin(
            hist_comp, it["base"], hoy_iso, mapa_pre,
            escalada_activa=False, es_verde_limpio=True
        )
        if st_rep["tiene_invalidation"] and st_rep["veces_win"] < 2 and not st_rep["en_confluencia"]:
            continue

        score_l6 = calcular_score_similitud_ley6(tec, st_rep, dias_activa=0, escalo_activa=False)
        info_t_v = estimar_ventana_tiempo_similitud(hist_comp, tec, st_rep, etapa=1, dias_maduracion_actual=0)
        it.update(tec)
        it["rep_hist"] = st_rep["total_rep"]
        it["rep_efectiva"] = st_rep["rep_efectiva"]
        it["escalo_prev"] = st_rep["escalo_color"]
        it["en_confluencia"] = st_rep["en_confluencia"]
        it["score_ley6"] = score_l6
        it["motivo_filtro_ley1"] = motivo_salud
        it["accion_prioridad"] = st_rep["accion_prioridad"]
        it["prioridad_rank"] = st_rep["prioridad_rank"]
        it["prob_historica_segmento"] = st_rep["prob_historica_segmento"]
        it["dias_estimados"] = info_t_v["dias_estimados"]
        it["ventana_dias"] = info_t_v["ventana_dias"]
        it["etiqueta_tiempo"] = info_t_v["etiqueta_tiempo"]
        it["uso_operativo"] = info_t_v["uso_operativo"]
        cand_verdes.append(it)

    picks_1star, dictamen = gemini_destacar_verdes(cand_verdes)

    for it in cand_verdes:
        sym, base = it["symbol"], it["base"]
        if base in picks_1star and sym not in posta:
            if it.get("en_confluencia") and it["rep_efectiva"] >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]:
                modo_ini = "MODO_1_CONFLUENCIA_ELITE"
            elif it["rep_efectiva"] >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or it.get("en_confluencia"):
                modo_ini = "MODO_1_VERDE_TOP"
            else:
                modo_ini = "RADAR_VERDE_ACUMULANDO_REP"

            posta[sym] = {
                "symbol": sym,
                "base": base,
                "fecha_iso": hoy_iso,
                "fecha_cambio_iso": hoy_iso,
                "fecha_corta": hoy_corta,
                "precio_inicio": it["precio_f"],
                "precio_actual": it["precio_f"],
                "prob_inicio": it["probabilidad_pct"],
                "prob_actual": it["probabilidad_pct"],
                "var_seq": 0.0,
                "etapa": 1,
                "paso": 1,
                "estrellas": 1,
                "rep_efectiva": it["rep_efectiva"],
                "en_confluencia": it.get("en_confluencia", False),
                "score_ley6": it["score_ley6"],
                "modo_leyes": modo_ini,
                "accion_prioridad": it.get("accion_prioridad", "OBSERVAR_VERDE_BASE"),
                "prioridad_rank": it.get("prioridad_rank", 2),
                "prob_conv_est": it.get("prob_historica_segmento", 43.2),
                "dias_estimados": it.get("dias_estimados", 6.0),
                "ventana_dias": it.get("ventana_dias", "4-6 días"),
                "etiqueta_tiempo": it.get("etiqueta_tiempo", "📅 Semanal (4-6d)"),
                "uso_operativo": it.get("uso_operativo", "PROGRAMAR_SEMANA_VERDE_4_6D"),
                "motivo": picks_1star[base],
                "tec": {
                    "var_1h": it["var_1h"],
                    "rsi_1h": it["rsi_1h"],
                    "ema_estado": it["ema_estado"],
                    "vol_surge": it["vol_surge"],
                    "estructura_1d": it["estructura_1d"],
                    "pos_rango_pct": it["pos_rango_pct"],
                    "vol_1d_ratio": it["vol_1d_ratio"],
                    "fib_tag": it.get("fib_tag", "")
                },
                "alerta_a2": False,
                "alerta_a3": False
            }
        menc[sym] = 2
        if sym not in historial["resumen_dia"]:
            historial["resumen_dia"].append(sym)

    verdes_fmt, amarillas_fmt, rojas_fmt = [], [], []

    cand_verdes.sort(
        key=lambda x: (
            x.get("prioridad_rank", 0),
            x.get("score_ley6", 0),
            x.get("en_confluencia", False),
            x.get("probabilidad_pct", 0)
        ),
        reverse=True
    )
    for it in cand_verdes[:LEYES_CONFIG["TOP_FINAL_VERDE"]]:
        sym, base = it["symbol"], it["base"]
        en_p1 = sym in posta and int(posta[sym].get("etapa", 1)) == 1
        d_p = posta.get(sym, {})
        verdes_fmt.append({
            "symbol": sym,
            "base": base,
            "estrellas": 1 if en_p1 else 0,
            "probabilidad_pct": it["probabilidad_pct"],
            "score_ley6": it.get("score_ley6", 0),
            "rep_efectiva": it.get("rep_efectiva", 1),
            "en_confluencia": it.get("en_confluencia", False),
            "accion_prioridad": d_p.get("accion_prioridad", it.get("accion_prioridad", "OBSERVAR_VERDE_BASE")),
            "prob_conv_est": d_p.get("prob_conv_est", it.get("prob_historica_segmento", 43.2)),
            "modo_leyes": d_p.get("modo_leyes", "MODO_1_VERDE_TOP" if (it.get("rep_efectiva", 1) >= 3 or it.get("en_confluencia")) else "RADAR_VERDE"),
            "dias_estimados": d_p.get("dias_estimados", it.get("dias_estimados", 6.0)),
            "ventana_dias": d_p.get("ventana_dias", it.get("ventana_dias", "4-6 días")),
            "etiqueta_tiempo": d_p.get("etiqueta_tiempo", it.get("etiqueta_tiempo", "📅 Semanal (4-6d)")),
            "uso_operativo": d_p.get("uso_operativo", it.get("uso_operativo", "PROGRAMAR_SEMANA_VERDE_4_6D")),
            "precio_inicio": float(d_p.get("precio_inicio", it["precio_f"])),
            "precio_f": it["precio_f"],
            "base_24h_f": it["base_24h_f"],
            "cambio_f": it["cambio_f"],
            "high_f": it["high_f"],
            "low_f": it["low_f"],
            "var_seq": float(d_p.get("var_seq", 0.0)),
            "fecha_corta": d_p.get("fecha_corta", hoy_corta),
            "motivo_ia": d_p.get("motivo", "") if en_p1 else "",
            "var_1h": it["var_1h"],
            "rsi_1h": it["rsi_1h"],
            "vol_surge": it["vol_surge"],
            "estructura_1d": it["estructura_1d"],
            "fib_tag": it.get("fib_tag", ""),
            "color_hex": "#00e676"
        })

    for sym, d in posta.items():
        mkt = mapa.get(sym)
        if not mkt:
            continue
        tec = d.get("tec") or analizar_historia_y_tecnico(session, sym)
        p_ini = float(d.get("precio_inicio", mkt["precio_f"]))
        p_act = float(mkt["precio_f"])
        var_real = ((p_act - p_ini) / p_ini) * 100 if p_ini > 0 else 0.0
        etapa = int(d.get("etapa", 1))

        item_posta = {
            "symbol": sym,
            "base": sym[:-4],
            "estrellas": etapa,
            "probabilidad_pct": int(d.get("blindaje_etapa1", d.get("prob_actual", tec.get("probabilidad_pct", 50)))),
            "score_ley6": d.get("score_ley6", 50.0),
            "rep_efectiva": d.get("rep_efectiva", 1),
            "en_confluencia": d.get("en_confluencia", False),
            "certificada_etapa1": bool(d.get("certificada_etapa1", False)),
            "tiene_invalidation": bool(d.get("tiene_invalidation", False)),
            "accion_prioridad": d.get("accion_prioridad", "OPERAR_ESCALADA" if etapa >= 2 else "OBSERVAR_VERDE_BASE"),
            "prob_conv_est": d.get("prob_conv_est", 67.2 if etapa >= 2 else 43.2),
            "modo_leyes": d.get("modo_leyes", ""),
            "dias_estimados": d.get("dias_estimados", 4.0 if etapa >= 2 else 6.0),
            "ventana_dias": d.get("ventana_dias", "2-4 días" if etapa == 3 else "4-6 días"),
            "etiqueta_tiempo": d.get("etiqueta_tiempo", "🎯 Corto Plazo (2-4d)"),
            "uso_operativo": d.get("uso_operativo", "ROJO_COMPRIMIDO_2_4D" if etapa == 3 else "PROGRAMAR_SEMANA_VERDE_4_6D"),
            "precio_inicio": p_ini,
            "precio_f": p_act,
            "base_24h_f": mkt["base_24h_f"],
            "cambio_f": mkt["cambio_f"],
            "high_f": mkt["high_f"],
            "low_f": mkt["low_f"],
            "var_seq": round(var_real, 2),
            "fecha_corta": d.get("fecha_corta", hoy_corta),
            "motivo_ia": d.get("motivo", ""),
            "var_1h": tec.get("var_1h", 0.0),
            "rsi_1h": tec.get("rsi_1h", 50.0),
            "vol_surge": tec.get("vol_surge", 1.0),
            "estructura_1d": tec.get("estructura_1d", "1d"),
            "fib_tag": tec.get("fib_tag", ""),
            "color_hex": "#ffd600" if etapa == 2 else "#ff1744"
        }
        if etapa == 2:
            amarillas_fmt.append(item_posta)
        elif etapa == 3:
            rojas_fmt.append(item_posta)

    rojas_fmt.sort(key=lambda x: (x["modo_leyes"].startswith("MODO_2_ROJO"), x.get("var_seq", 0) <= LEYES_CONFIG["MAX_AVANCE_ENTRADA_ROJO_PCT"], x.get("prob_conv_est", 0), x["probabilidad_pct"]), reverse=True)
    amarillas_fmt.sort(key=lambda x: (x["modo_leyes"] == "PRIORIDAD_A_SEMANAL_LEY4", x.get("prob_conv_est", 0), x["probabilidad_pct"]), reverse=True)

    historial.update({
        "mencionadas": menc,
        "posta": posta,
        "verdes_hoy": sorted(list(verdes_hoy))
    })
    guardar_historial(historial)
    return {
        "ROJO": rojas_fmt[:LEYES_CONFIG["CUPO_MAX_MODO2"]],
        "AMARILLO": amarillas_fmt[:8],
        "VERDE": verdes_fmt
    }, historial, dictamen, alertas, mapa


def _evaluar_evolucion_historica_binance(session, sym, fecha_iso, p_inicio, p_actual_mkt):
    try:
        dt_ini = datetime.strptime(_parsear_fecha_excel(fecha_iso).strftime("%Y-%m-%d"), '%Y-%m-%d').replace(tzinfo=TZ_ART)
        start_ms = int(dt_ini.timestamp() * 1000)
    except Exception:
        return None

    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r = session.get(
                f"{base_url}/api/v3/klines",
                params={"symbol": sym, "interval": "1h", "startTime": start_ms, "limit": 120},
                timeout=7
            )
            if r.status_code == 200:
                kl = r.json()
                if not kl or p_inicio <= 0:
                    continue
                highs = [float(x[2]) for x in kl]
                lows = [float(x[3]) for x in kl]
                closes = [float(x[4]) for x in kl]

                max_p = max(highs + ([p_actual_mkt] if p_actual_mkt > 0 else []))
                min_p = min(lows + ([p_actual_mkt] if p_actual_mkt > 0 else []))
                max_gain = round(((max_p - p_inicio) / p_inicio) * 100, 2)
                max_dd = round(((min_p - p_inicio) / p_inicio) * 100, 2)

                idx_pico = highs.index(max(highs)) if highs else 0
                tiempo_pico_h = round(float(idx_pico + 1), 1)

                ret_24h = round(((closes[min(23, len(closes) - 1)] - p_inicio) / p_inicio) * 100, 2) if len(closes) >= 12 else None
                ret_48h = round(((closes[min(47, len(closes) - 1)] - p_inicio) / p_inicio) * 100, 2) if len(closes) >= 36 else None
                ret_72h = round(((closes[min(71, len(closes) - 1)] - p_inicio) / p_inicio) * 100, 2) if len(closes) >= 60 else None

                return {
                    "precio_max": round(max_p, 8),
                    "precio_min": round(min_p, 8),
                    "max_gain_pct": max_gain,
                    "max_dd_pct": max_dd,
                    "tiempo_pico_h": tiempo_pico_h,
                    "ret_24h_pct": ret_24h,
                    "ret_48h_pct": ret_48h,
                    "ret_72h_pct": ret_72h
                }
        except Exception:
            continue
    return None


def _cargar_filas_excel_en_historial(hist_comp):
    base_source = None
    for candidate in [EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE, PRECISION_V3_FILE]:
        if candidate and os.path.exists(candidate):
            base_source = candidate
            break
    if not base_source:
        return

    try:
        wb = openpyxl.load_workbook(base_source, data_only=True)
        if "3_REGISTRO_MAESTRO" in wb.sheetnames:
            ws = wb["3_REGISTRO_MAESTRO"]
            for r in range(5, ws.max_row + 1):
                fec = ws.cell(r, 2).value
                mon = ws.cell(r, 6).value
                if not fec or not mon:
                    continue
                fecha_dt = _parsear_fecha_excel(fec)
                fecha = fecha_dt.strftime("%Y-%m-%d")
                moneda = str(mon).strip().upper()
                if not fecha or not moneda or es_moneda_excluida(moneda):
                    continue
                sym = f"{moneda}USDT"
                key = f"{sym}_{fecha}"

                cat = str(ws.cell(r, 7).value or "VERDE").strip().upper()
                etapa_lbl = str(ws.cell(r, 8).value or "").strip()
                if "ROJ" in cat or "3⭐⭐⭐" in etapa_lbl:
                    etapa_max = 3
                    etiqueta_etapa = etapa_lbl or "3⭐⭐⭐ ROJO CERTIFICADO"
                elif "AMAR" in cat or "2⭐⭐" in etapa_lbl:
                    etapa_max = 2
                    etiqueta_etapa = etapa_lbl or "2⭐⭐ AMARILLO"
                else:
                    etapa_max = 1
                    etiqueta_etapa = etapa_lbl or "1⭐ VERDE"

                p_ini = float(ws.cell(r, 9).value or 0.0)
                p_max = float(ws.cell(r, 14).value or 0.0)
                max_gain_raw = ws.cell(r, 15).value
                max_dd_raw = ws.cell(r, 16).value
                t_pico_raw = ws.cell(r, 17).value
                ret_24h_raw = ws.cell(r, 19).value
                ret_48h_raw = ws.cell(r, 20).value
                est_1d = str(ws.cell(r, 21).value or "").strip()
                fib_tag = str(ws.cell(r, 22).value or "").strip()
                rsi_1h = ws.cell(r, 23).value
                res_aud = str(ws.cell(r, 24).value or "").strip()
                paso_pre = str(ws.cell(r, 25).value or "").strip()
                operada = str(ws.cell(r, 26).value or "").strip()
                origen = str(ws.cell(r, 27).value or "").strip()

                max_gain_pct = round(float(max_gain_raw) * 100.0, 2) if isinstance(max_gain_raw, (int, float)) else (
                    round(((p_max - p_ini) / p_ini) * 100.0, 2) if (p_ini > 0 and p_max > 0) else 0.0
                )
                max_dd_pct = round(float(max_dd_raw) * 100.0, 2) if isinstance(max_dd_raw, (int, float)) else 0.0

                entry = hist_comp.get(key, {})
                entry.update({
                    "id": key,
                    "symbol": sym,
                    "ticker": moneda,
                    "fecha_deteccion": fecha,
                    "etapa_max": max(int(entry.get("etapa_max", 1)), etapa_max),
                    "etiqueta_etapa": etiqueta_etapa,
                    "precio_inicio": p_ini if p_ini > 0 else float(entry.get("precio_inicio") or 0.0),
                    "precio_actual": float(entry.get("precio_actual") or p_max or p_ini or 0.0),
                    "precio_max": max(float(entry.get("precio_max") or 0.0), p_max, p_ini),
                    "max_gain_pct": max(float(entry.get("max_gain_pct") or 0.0), max_gain_pct),
                    "max_dd_pct": max_dd_pct,
                    "tiempo_pico_h": float(t_pico_raw) if isinstance(t_pico_raw, (int, float)) and float(t_pico_raw) > 0 else float(entry.get("tiempo_pico_h") or 0.0),
                    "ret_24h_pct": round(float(ret_24h_raw) * 100.0, 2) if isinstance(ret_24h_raw, (int, float)) else entry.get("ret_24h_pct"),
                    "ret_48h_pct": round(float(ret_48h_raw) * 100.0, 2) if isinstance(ret_48h_raw, (int, float)) else entry.get("ret_48h_pct"),
                    "estructura_1d": est_1d or entry.get("estructura_1d") or "1d",
                    "fib_tag": fib_tag or entry.get("fib_tag") or "",
                    "rsi_1h": float(rsi_1h) if isinstance(rsi_1h, (int, float)) else entry.get("rsi_1h", 50.0),
                    "resultado_real": res_aud or entry.get("resultado_real") or "EN_MADURACION (<=3d)",
                    "paso_pre_exp": paso_pre or entry.get("paso_pre_exp") or ("SÍ (Pre-Exp)" if etapa_max == 3 else "NO"),
                    "operada_trader": operada or entry.get("operada_trader") or "NO",
                    "origen_dato": origen or entry.get("origen_dato") or "Bot Cazador Táctico",
                })
                hist_comp[key] = entry
    except Exception as e:
        log.warning(f"Error cargando filas históricas desde Excel: {e}")


def actualizar_historial_completo_tactico(session, historial, mapa_mkt, mapa_pre=None, grupos=None):
    mapa_pre = mapa_pre or {}
    grupos = grupos or {}
    hist_comp = historial.setdefault("historial_completo", {})
    _cargar_filas_excel_en_historial(hist_comp)

    for k in list(hist_comp.keys()):
        tk = str(hist_comp[k].get("ticker") or k.split("_")[0]).strip().upper()
        if es_moneda_excluida(tk):
            del hist_comp[k]

    hoy_iso = ahora_art().strftime('%Y-%m-%d')
    hoy_dt = ahora_art().date()

    for it_v in grupos.get("VERDE", []):
        sym = it_v["symbol"]
        if es_moneda_excluida(sym):
            continue
        key = f"{sym}_{hoy_iso}"
        p_ini = float(it_v.get("precio_inicio") or it_v.get("precio_f") or 0.0)
        p_act = float(it_v.get("precio_f") or p_ini)
        if key not in hist_comp and p_ini > 0:
            hist_comp[key] = {
                "id": key,
                "symbol": sym,
                "ticker": it_v.get("base", sym[:-4]),
                "fecha_deteccion": hoy_iso,
                "etapa_max": 1,
                "etiqueta_etapa": "1⭐ VERDE" if int(it_v.get("estrellas", 0)) >= 1 else "VERDE RADAR TOP 5",
                "precio_inicio": p_ini,
                "precio_actual": p_act,
                "probabilidad": int(it_v.get("probabilidad_pct", 45)),
                "estructura_1d": it_v.get("estructura_1d", "Suelo / Base 1d"),
                "fib_tag": it_v.get("fib_tag", ""),
                "rsi_1h": float(it_v.get("rsi_1h", 50.0)),
                "vol_surge": float(it_v.get("vol_surge", 1.0)),
                "ventana_dias": it_v.get("ventana_dias", "4-6 días"),
                "motivo": it_v.get("motivo_ia") or "Top 5 Verde Limpio (Ley 1 & 2)",
                "auditada_completa": False
            }

    for sym, info in historial.get("graduadas_pre_explosion", {}).items():
        if es_moneda_excluida(sym):
            continue
        f_iso = _parsear_fecha_excel(info.get("fecha_iso", hoy_iso)).strftime("%Y-%m-%d")
        key = f"{sym}_{f_iso}"
        if key not in hist_comp and float(info.get("precio_ref", 0.0)) > 0:
            hist_comp[key] = {
                "id": key,
                "symbol": sym,
                "ticker": info.get("base", sym[:-4]),
                "fecha_deteccion": f_iso,
                "etapa_max": int(info.get("estrellas", 3)),
                "etiqueta_etapa": "3⭐⭐⭐ ROJO CERTIFICADO",
                "precio_inicio": float(info.get("precio_ref", 0.0)),
                "precio_actual": float(info.get("precio_ref", 0.0)),
                "probabilidad": int(info.get("probabilidad_pct", 70)),
                "estructura_1d": "Recuperación / Base",
                "fib_tag": "Fib Auditado",
                "rsi_1h": 55.0,
                "vol_surge": 1.2,
                "ventana_dias": info.get("ventana_dias", "2-4 días"),
                "motivo": info.get("origen", "GRADUADA_HISTORICA"),
                "auditada_completa": False
            }

    if os.path.exists(HISTORIAL_GANADORAS_FILE):
        try:
            with open(HISTORIAL_GANADORAS_FILE, 'r', encoding='utf-8') as f:
                dg = json.load(f)
            for sym, rinfo in (dg.get("registro_verdes") or {}).items():
                if es_moneda_excluida(sym):
                    continue
                if str(rinfo.get("origen") or "").startswith("CAZADOR_TACTICO"):
                    f_iso = _parsear_fecha_excel(rinfo.get("fecha_verde", hoy_iso)).strftime("%Y-%m-%d")
                    key = f"{sym}_{f_iso}"
                    p_ref = float(rinfo.get("precio_verde") or 0.0)
                    if key not in hist_comp and p_ref > 0:
                        hist_comp[key] = {
                            "id": key,
                            "symbol": sym,
                            "ticker": rinfo.get("ticker", sym[:-4]),
                            "fecha_deteccion": f_iso,
                            "etapa_max": 3,
                            "etiqueta_etapa": "3⭐⭐⭐ ROJO CERTIFICADO",
                            "precio_inicio": p_ref,
                            "precio_actual": p_ref,
                            "probabilidad": 75,
                            "estructura_1d": "Suelo / Base 1d",
                            "fib_tag": "Fib Auditado",
                            "rsi_1h": 55.0,
                            "vol_surge": 1.3,
                            "ventana_dias": rinfo.get("ventana_tiempo_est", "2-4 días"),
                            "motivo": "Importada de Auditoría Excel",
                            "auditada_completa": False
                        }
        except Exception:
            pass

    for sym, info in historial.get("posta", {}).items():
        if es_moneda_excluida(sym):
            continue
        f_iso = _parsear_fecha_excel(info.get("fecha_iso", hoy_iso)).strftime("%Y-%m-%d")
        key = f"{sym}_{f_iso}"
        etapa = int(info.get("etapa", 1))
        etiqueta = "3⭐⭐⭐ ROJO CERTIFICADO" if etapa == 3 else ("2⭐⭐ AMARILLO" if etapa == 2 else "1⭐ VERDE")
        tec = info.get("tec") or {}
        p_ini = float(info.get("precio_inicio", 0.0))
        p_act = float(info.get("precio_actual", p_ini))

        if key not in hist_comp:
            hist_comp[key] = {
                "id": key,
                "symbol": sym,
                "ticker": sym[:-4],
                "fecha_deteccion": f_iso,
                "etapa_max": etapa,
                "etiqueta_etapa": etiqueta,
                "precio_inicio": p_ini,
                "precio_actual": p_act,
                "probabilidad": int(info.get("blindaje_etapa1", info.get("prob_actual", 50))),
                "estructura_1d": tec.get("estructura_1d", "1d"),
                "fib_tag": tec.get("fib_tag", ""),
                "rsi_1h": tec.get("rsi_1h", 50.0),
                "vol_surge": tec.get("vol_surge", 1.0),
                "ventana_dias": info.get("ventana_dias", "4-6 días"),
                "motivo": info.get("motivo", ""),
                "auditada_completa": False
            }
        else:
            reg = hist_comp[key]
            if etapa >= int(reg.get("etapa_max", 1)):
                reg["etapa_max"] = etapa
                reg["etiqueta_etapa"] = etiqueta
            if p_act > 0:
                reg["precio_actual"] = p_act
            reg["probabilidad"] = max(int(reg.get("probabilidad", 50)), int(info.get("blindaje_etapa1", info.get("prob_actual", 50))))
            if info.get("ventana_dias"):
                reg["ventana_dias"] = info["ventana_dias"]
            if info.get("motivo"):
                reg["motivo"] = info["motivo"]
            if tec.get("estructura_1d"):
                reg["estructura_1d"] = tec["estructura_1d"]
            if tec.get("fib_tag"):
                reg["fib_tag"] = tec["fib_tag"]

    actualizaciones_klines = 0
    for key, reg in hist_comp.items():
        sym = reg["symbol"]
        tk_up = str(reg.get("ticker") or sym[:-4]).strip().upper()
        reg["en_confluencia"] = bool(mapa_pre.get(tk_up, {}).get("en_pre_explosion", False))

        mkt = mapa_mkt.get(sym, {})
        p_act = float(mkt.get("precio_f") or reg.get("precio_actual") or 0.0)
        if p_act > 0:
            reg["precio_actual"] = p_act
        p_ini = float(reg.get("precio_inicio") or 0.0)
        if p_ini <= 0:
            continue

        d_det = _parsear_fecha_excel(reg.get("fecha_deteccion", hoy_iso))
        reg["fecha_deteccion"] = d_det.strftime("%Y-%m-%d")
        dias_trans = (hoy_dt - d_det).days

        if not reg.get("auditada_completa") and actualizaciones_klines < MAX_BACKFILL_KLINES_POR_CICLO:
            ev = _evaluar_evolucion_historica_binance(session, sym, reg["fecha_deteccion"], p_ini, p_act)
            actualizaciones_klines += 1
            if ev:
                reg.update(ev)
                if dias_trans >= 5:
                    reg["auditada_completa"] = True

        var_actual = round(((p_act - p_ini) / p_ini) * 100, 2) if p_act > 0 else 0.0
        reg["var_actual_pct"] = var_actual
        max_g = float(reg.get("max_gain_pct") if reg.get("max_gain_pct") is not None else max(0.0, var_actual))
        max_dd = float(reg.get("max_dd_pct") if reg.get("max_dd_pct") is not None else min(0.0, var_actual))
        reg["max_gain_pct"] = max_g
        reg["max_dd_pct"] = max_dd

        res_prev = str(reg.get("resultado_real") or "").strip()
        if max_g >= 8.0:
            reg["resultado_real"] = "REBOTE_EXITOSO (>=+8%)"
        elif max_g >= 4.0 and res_prev in ("", "EN_MADURACION (<=3d)", "LATERAL_SIN_IMPULSO", "INVALIDADA (<-7%)"):
            reg["resultado_real"] = "AVANCE_MODERADO (+4% a +8%)"
        elif not res_prev:
            if dias_trans <= 3:
                reg["resultado_real"] = "EN_MADURACION (<=3d)"
            elif max_dd <= -7.0:
                reg["resultado_real"] = "INVALIDADA (<-7%)"
            else:
                reg["resultado_real"] = "LATERAL_SIN_IMPULSO"

    guardar_historial(historial)
    return hist_comp


def ejecutar_asistente_ia_tactico(hist_comp, grupos, historial, mapa_pre=None):
    mapa_pre = mapa_pre or {}
    registros = [r for r in hist_comp.values() if not es_moneda_excluida(r.get("ticker", ""))]
    total = len(registros)
    hoy_iso = ahora_art().strftime('%Y-%m-%d')
    hoy_corta = ahora_art().strftime('%d/%m')

    exitosos = [r for r in registros if r.get("max_gain_pct", 0.0) >= 6.0]
    tasa_exito = round((len(exitosos) / total) * 100, 1) if total > 0 else 0.0
    prom_max_gain = round(sum(r.get("max_gain_pct", 0.0) for r in registros) / total, 2) if total > 0 else 0.0

    dds_ganadoras = [abs(r.get("max_dd_pct", 0.0)) for r in exitosos if r.get("max_dd_pct") is not None]
    dd_tipico_rebote = round(sorted(dds_ganadoras)[len(dds_ganadoras) // 2], 2) if dds_ganadoras else 3.8
    stop_sugerido_global = round(min(7.5, max(3.5, dd_tipico_rebote + 1.2)), 1)

    stats_etapas = []
    for et, nombre_et in [(3, "3⭐⭐⭐ ROJO CERTIFICADO"), (2, "2⭐⭐ AMARILLO"), (1, "1⭐ VERDE")]:
        sub = [r for r in registros if int(r.get("etapa_max", 1)) == et]
        if sub:
            ok_sub = [r for r in sub if r.get("max_gain_pct", 0.0) >= 6.0]
            dds_sub = [abs(r.get("max_dd_pct", 0.0)) for r in ok_sub] or [abs(r.get("max_dd_pct", 0.0)) for r in sub]
            dd_med = round(sorted(dds_sub)[len(dds_sub) // 2], 2) if dds_sub else 3.5
            stats_etapas.append({
                "categoria": nombre_et,
                "cantidad": len(sub),
                "aciertos_6pct": len(ok_sub),
                "efectividad_pct": round((len(ok_sub) / len(sub)) * 100, 1),
                "max_gain_prom_pct": round(sum(r.get("max_gain_pct", 0.0) for r in sub) / len(sub), 2),
                "dd_previo_mediano_pct": -dd_med,
                "stop_optimo_pct": -round(min(7.5, max(3.5, dd_med + 1.2)), 1)
            })

    stats_estructuras = []
    for est_1d in ["Suelo / Base 1d", "Recuperación 1d", "Tramo Alto 1d"]:
        sub = [r for r in registros if est_1d.lower() in str(r.get("estructura_1d", "")).lower()]
        if sub:
            ok_sub = [r for r in sub if r.get("max_gain_pct", 0.0) >= 6.0]
            dds_sub = [abs(r.get("max_dd_pct", 0.0)) for r in sub]
            dd_med = round(sorted(dds_sub)[len(dds_sub) // 2], 2) if dds_sub else 3.5
            stats_estructuras.append({
                "categoria": est_1d,
                "cantidad": len(sub),
                "aciertos_6pct": len(ok_sub),
                "efectividad_pct": round((len(ok_sub) / len(sub)) * 100, 1),
                "max_gain_prom_pct": round(sum(r.get("max_gain_pct", 0.0) for r in sub) / len(sub), 2),
                "dd_previo_mediano_pct": -dd_med,
                "stop_optimo_pct": -round(min(7.5, max(3.5, dd_med + 1.2)), 1)
            })

    activas_eval = []
    vistas = set()
    for grp_name in ["ROJO", "AMARILLO", "VERDE"]:
        for it in grupos.get(grp_name, []):
            sym = it["symbol"]
            if sym in vistas:
                continue
            vistas.add(sym)
            est = int(it.get("estrellas", 0))
            st_rep = obtener_stats_recurrencia_coin(
                hist_comp, it["base"], hoy_iso, mapa_pre,
                escalada_activa=(grp_name in ("ROJO", "AMARILLO")), es_verde_limpio=True
            )
            rep_ef = st_rep["rep_efectiva"]
            en_conf = st_rep["en_confluencia"]
            prob_seg = st_rep["prob_historica_segmento"]
            accion_prio = st_rep["accion_prioridad"]
            stop_coin = -stop_sugerido_global if est >= 2 else -round(stop_sugerido_global + 0.8, 1)

            bloqueo_inval = st_rep["tiene_invalidation"] and st_rep["veces_win"] < 2 and not en_conf
            es_prioridad_etapa2 = (
                not bloqueo_inval
                and (
                    (grp_name == "ROJO" and (rep_ef >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf))
                    or (grp_name == "AMARILLO" and en_conf and float(it.get("score_ley6", 0)) >= 70.0)
                    or (grp_name == "AMARILLO" and rep_ef >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] and float(it.get("score_ley6", 0)) >= 72.0)
                )
            )
            destino_ia = "PRIORIDAD_ETAPA_2 (PRE-EXPLOSIÓN)" if es_prioridad_etapa2 else f"SEGUIMIENTO_{grp_name} (ETAPA 1)"

            activas_eval.append({
                "symbol": sym,
                "ticker": it["base"],
                "etapa_actual": grp_name,
                "estrellas": est,
                "blindaje_pct": it.get("probabilidad_pct", 50),
                "conv_historica_segmento_pct": prob_seg,
                "accion_prioridad": accion_prio,
                "destino_ia": destino_ia,
                "pasa_etapa2": es_prioridad_etapa2,
                "score_ley6": it.get("score_ley6", 50.0),
                "recurrencia": rep_ef,
                "en_confluencia": en_conf,
                "dias_estimados": it.get("dias_estimados", 4.0),
                "ventana_dias": it.get("ventana_dias", "4-6 días"),
                "etiqueta_tiempo": it.get("etiqueta_tiempo", "📅 Semanal (4-6d)"),
                "uso_operativo": it.get("uso_operativo", "PROGRAMAR_SEMANA_VERDE_4_6D"),
                "precio_inicio": it.get("precio_inicio", it.get("precio_f", 0.0)),
                "precio_actual": it.get("precio_f", 0.0),
                "var_seq_pct": it.get("var_seq", 0.0),
                "estructura_1d": it.get("estructura_1d", ""),
                "fib_tag": it.get("fib_tag", ""),
                "rsi_1h": it.get("rsi_1h", 50.0),
                "vol_surge": it.get("vol_surge", 1.0),
                "stop_sugerido_pct": stop_coin,
                "horizonte_horas": int(round(float(it.get("dias_estimados", 3.0)) * 24)),
                "accion_matriz": f"{destino_ia} | {it.get('uso_operativo', '')}",
                "dictamen_ia": it.get("motivo_ia") or (
                    f"[{destino_ia}] {it.get('etiqueta_tiempo', '')} | Rep {rep_ef} | Conv.Hist {prob_seg}% | Score {it.get('score_ley6', 50)}."
                )
            })

    activas_eval.sort(
        key=lambda x: (
            x["pasa_etapa2"],
            x["estrellas"],
            x["conv_historica_segmento_pct"],
            x["score_ley6"],
            -x["dias_estimados"]
        ),
        reverse=True
    )

    diagnostico_global = (
        f"Base histórica de {total} señales auditadas | Flujo 4 Fases (Verde -> Amarillo Filtro Hist -> Rojo -> Ranking IA) "
        f"+ Similitud Temporal (2d/4d Rojo Comprimido vs 4d/8d Programación Semanal Verde). Stop óptimo: -{stop_sugerido_global}%."
    )

    if GEMINI_API_KEY and genai is not None and (activas_eval or stats_etapas):
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            resumen_stats = "\n".join([
                f"- {s['categoria']}: {s['cantidad']} señales, efectividad {s['efectividad_pct']}%, máx gain prom +{s['max_gain_prom_pct']}%, DD previo {s['dd_previo_mediano_pct']}%"
                for s in (stats_etapas + stats_estructuras)
            ])
            resumen_act = "\n".join([
                f"- {a['ticker']} ({a['etapa_actual']}, [{a['destino_ia']}], ventana {a['ventana_dias']}, blindaje {a['blindaje_pct']}%, convHist {a['conv_historica_segmento_pct']}%, Rep {a['recurrencia']}): {a['estructura_1d']}, RSI {a['rsi_1h']}"
                for a in activas_eval[:12]
            ])
            prompt = (
                "Sos el Asistente IA Juez de Etapa 1 (CAZADOR TÁCTICO) en Binance Spot. "
                "Ya filtraste Falsos Verdes y estimaste la ventana temporal de subida (2d/4d para Rojo comprimido; 4d/8d para programar Verde semanal). "
                "Devolvé SOLO JSON válido:\n"
                '{"diagnostico_global":"2 oraciones concretas sobre las prioridades que pasan a Etapa 2 Pre-Explosión y la programación semanal", '
                '"dictamenes":{"TICKER":"recomendación táctica de 1 línea con ventana temporal y gestión de riesgo"}}\n\n'
                f"Estadísticas reales:\n{resumen_stats}\n\nSeñales evaluadas:\n{resumen_act}"
            )
            for mod in MODELOS_GEMINI_TACTICO:
                try:
                    resp = client.models.generate_content(model=mod, contents=prompt)
                    if resp and resp.text:
                        raw = resp.text.strip()
                        raw = re.sub(r'^```(?:json)?\s*|\s*```$', '', raw).strip()
                        parsed = json.loads(raw)
                        if isinstance(parsed, dict):
                            if parsed.get("diagnostico_global"):
                                diagnostico_global = str(parsed["diagnostico_global"]).strip()
                            d_map = parsed.get("dictamenes") or {}
                            for a in activas_eval:
                                if a["ticker"] in d_map:
                                    a["dictamen_ia"] = str(d_map[a["ticker"]]).strip()
                        break
                except Exception:
                    continue
        except Exception as e:
            log.warning(f"Fallback Asistente IA Táctico: {e}")

    grad = historial.get("graduadas_pre_explosion", {})
    ranking_prioridad_etapa2 = [a for a in activas_eval if a["pasa_etapa2"]]
    seguimiento_etapa1 = [a for a in activas_eval if not a["pasa_etapa2"]]

    for p_item in ranking_prioridad_etapa2:
        sym = p_item["symbol"]
        grad[sym] = {
            "symbol": sym,
            "base": p_item["ticker"],
            "estrellas": p_item["estrellas"],
            "probabilidad_pct": int(p_item["blindaje_pct"]),
            "precio_ref": float(p_item["precio_actual"]),
            "fecha_iso": hoy_iso,
            "fecha_corta": hoy_corta,
            "origen": "CAZADOR_TACTICO_PRIORIDAD_IA",
            "certificada_etapa1": True,
            "cumple_ley1": True,
            "en_confluencia": p_item["en_confluencia"],
            "recurrencia_cazador": p_item["recurrencia"],
            "ventana_tiempo_est": p_item["ventana_dias"],
            "dias_subida_est": p_item["dias_estimados"],
            "accion_prioridad": p_item["accion_prioridad"],
            "prob_conv_est": p_item["conv_historica_segmento_pct"],
            "blindaje_etapa1": int(p_item["blindaje_pct"])
        }
        inyectar_prioridad_en_etapa2(
            sym=sym,
            base=p_item["ticker"],
            p_act=float(p_item["precio_actual"]),
            motivo=p_item["dictamen_ia"],
            rep_hist=p_item["recurrencia"],
            ventana_tiempo=p_item["ventana_dias"],
            dias_est=p_item["dias_estimados"],
            score_ley6=p_item["score_ley6"],
            conv_est=p_item["conv_historica_segmento_pct"],
        )

    historial["graduadas_pre_explosion"] = grad
    guardar_historial(historial)

    reporte_json = {
        "etapa": "CAZADOR_TACTICO",
        "actualizado_art": ahora_art().strftime('%Y-%m-%d %H:%M:%S ART'),
        "total_senales_historicas": total,
        "tasa_exito_6pct": tasa_exito,
        "prom_max_gain_pct": prom_max_gain,
        "dd_tipico_previo_rebote_pct": -dd_tipico_rebote,
        "stop_optimo_sugerido_pct": -stop_sugerido_global,
        "benchmark_conversion_filtros": BENCHMARK_CONVERSION,
        "diagnostico_global": diagnostico_global,
        "auditoria_por_etapa": stats_etapas,
        "auditoria_por_estructura": stats_estructuras,
        "ranking_prioridad_etapa2": ranking_prioridad_etapa2,
        "seguimiento_verde_amarillo": seguimiento_etapa1,
        "senales_activas_evaluadas": activas_eval
    }

    try:
        with open(REPORTE_IA_TACTICO_FILE, 'w', encoding='utf-8') as f:
            json.dump(reporte_json, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error guardando {REPORTE_IA_TACTICO_FILE}: {e}")

    return reporte_json


# ==============================================================================
# 7. EXCEL MAESTRO DE 6 HOJAS + GRÁFICOS + CACHÉ DE FÓRMULAS + TELEGRAM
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
        (ws1, "CAZADOR TÁCTICO • RESUMEN MENSUAL IA"),
        (ws2, "CAZADOR TÁCTICO • RADAR ACTIVO IA & RANKING PRIORIDAD ETAPA 2"),
        (ws3, "CAZADOR TÁCTICO • REGISTRO MAESTRO CONSOLIDADO"),
        (ws4, "CAZADOR TÁCTICO • RANKING MAESTRO DE MONEDAS ÚNICAS"),
        (ws5, "CAZADOR TÁCTICO • AUDITORÍA DE SETUPS Y CALIBRACIÓN"),
        (ws6, "CAZADOR TÁCTICO • EMBUDO EXCLUYENTE 6 LEYES (100%)"),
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
    kpis1 = [
        ("Señales Totales del Mes", '=COUNTIF(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4)', "Cantidad de detecciones en el período"),
        ("Aprobadas a Pre-Explosión (Ley 1)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"APROBADA_A_PRE_EXPLOSION")', "Cumplen potencial limpio + Rep>=3 + Escalada (69.8%)"),
        ("Confluencia Cazador + Pre-Exp", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$AI$5:$AI$5000,"SÍ*")', "Detectadas en ambos radares (65.5% conv.)"),
        ("Rebotes Exitosos (>= +8%)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,">=0.08")', "Señales que alcanzaron +8% o más"),
        ("Descartadas Maleza / Caída Libre", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$AH$5:$AH$5000,"DESCARTADA_MALEZA")', "Bloqueadas por Filtro Ley 1"),
    ]
    for idx, (m, f_val, det) in enumerate(kpis1, 7):
        ws1.cell(idx, 1, m).border = BORDER
        c_v = ws1.cell(idx, 2, f_val)
        c_v.border = BORDER
        c_v.number_format = "#,##0"
        ws1.cell(idx, 3, det).border = BORDER

    hdrs2 = [
        "MONEDA", "ETAPA ACTUAL", "BLINDAJE IA", "PRECIO INICIO", "PRECIO ACTUAL", "VAR %",
        "ESTRUCTURA 1D", "VENTANA TIEMPO", "STOP ÓPTIMO", "CLASIFICACIÓN IA (ETAPA 2 vs SEGUIMIENTO)", "DICTAMEN IA"
    ]
    for ci, ht in enumerate(hdrs2, 1):
        c = ws2.cell(4, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    hdrs3 = [
        "ID", "Fecha", "Período (AAAA-MM)", "Nombre Mes", "Hora", "Moneda", "Catalogación", "Etapa / Blindaje",
        "Precio Inicial ($)", "Var. 24h Detec. (%)", "Vol. 1h (x)", "Taker Buy (%)", "Contexto BTC",
        "Precio Máximo ($)", "Máx. Subida (%)", "Máx. Caída DD (%)", "Tiempo al Pico (h)", "Orden Movimiento",
        "Retorno 24h (%)", "Retorno 48h (%)", "Estructura 1D", "Fibonacci", "RSI 1h",
        "Resultado Auditado", "Pasó Pre-Exp", "Operada Trader", "Origen Dato"
    ]
    for ci, ht in enumerate(hdrs3, 1):
        c = ws3.cell(4, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    hdrs4 = [
        "N°", "Moneda", "Rep. Históricas", "Rep. Mes Actual", "Veces VERDE", "Veces AMARILLA", "Veces ROJA",
        "% Verdes", "1ª Aparición", "Última Aparición", "Mejor Subida (%)", "Peor Caída DD (%)",
        "Tiempo Prom. Pico (h)", "Veces Subió 1°", "Rebotes >= +8%", "Catalogación Dominante", "Diagnóstico / Prioridad"
    ]
    for ci, ht in enumerate(hdrs4, 1):
        c = ws4.cell(4, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    hdrs5 = ["CATEGORÍA / SETUP", "SEÑALES", "ACIERTOS >=6%", "EFECTIVIDAD %", "MÁX GAIN PROM", "DD MEDIANO", "STOP ÓPTIMO"]
    for ci, ht in enumerate(hdrs5, 1):
        c = ws5.cell(5, ci, ht)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    return wb


def _compilar_estadisticas_por_moneda(ws_reg, aprobadas_etapa2_set=None):
    aprobadas_etapa2_set = aprobadas_etapa2_set or set()
    stats = {}
    for r in range(5, ws_reg.max_row + 1):
        mon_val = ws_reg.cell(r, 6).value
        if not mon_val:
            continue
        mon = str(mon_val).strip().upper()
        if es_moneda_excluida(mon):
            continue
        fec_val = ws_reg.cell(r, 2).value
        fec_dt = _parsear_fecha_excel(fec_val) if fec_val else None

        cat = str(ws_reg.cell(r, 7).value or "VERDE").strip().upper()
        p_ini = ws_reg.cell(r, 9).value
        p_max = ws_reg.cell(r, 14).value
        sub_raw = ws_reg.cell(r, 15).value
        dd_raw = ws_reg.cell(r, 16).value
        tp_raw = ws_reg.cell(r, 17).value
        ord_mov = str(ws_reg.cell(r, 18).value or "").strip().upper()
        j_24h = ws_reg.cell(r, 10).value
        conf_val = str(ws_reg.cell(r, 35).value or "").strip().upper()
        res_aud = str(ws_reg.cell(r, 24).value or "").strip().upper()

        if isinstance(sub_raw, (int, float)):
            sub_val = float(sub_raw)
        elif isinstance(p_ini, (int, float)) and isinstance(p_max, (int, float)) and float(p_ini) > 0:
            sub_val = (float(p_max) - float(p_ini)) / float(p_ini)
        else:
            sub_val = 0.0

        dd_val = float(dd_raw) if isinstance(dd_raw, (int, float)) else 0.0
        j_val = float(j_24h) if isinstance(j_24h, (int, float)) else 0.0
        tp_val = float(tp_raw) if isinstance(tp_raw, (int, float)) else 0.0

        caida_libre = ("INVALIDADA" in res_aud) or (dd_val <= -0.07) or (j_val <= -0.04 and ord_mov == "CAYÓ PRIMERO")
        falso_verde = caida_libre or (cat == "VERDE" and ord_mov == "CAYÓ PRIMERO" and dd_val <= -0.035) or (cat == "VERDE" and ord_mov == "LATERAL" and sub_val < 0.04)
        es_verde_limpia = (cat == "VERDE" and not falso_verde)

        st = stats.setdefault(mon, {
            "rep": 0,
            "verdes": 0,
            "amarillas": 0,
            "rojas": 0,
            "f_min": fec_dt,
            "f_max": fec_dt,
            "max_sub": sub_val,
            "min_dd": dd_val,
            "sum_tp": 0.0,
            "subio_1ro": 0,
            "wins_8": 0,
            "verdes_limpias": 0,
            "en_confluencia": False,
            "aprobada_ia": (mon in aprobadas_etapa2_set),
        })
        st["rep"] += 1
        if cat == "VERDE":
            st["verdes"] += 1
        elif cat == "AMARILLA":
            st["amarillas"] += 1
        elif cat == "ROJA":
            st["rojas"] += 1

        if fec_dt:
            if st["f_min"] is None or fec_dt < st["f_min"]:
                st["f_min"] = fec_dt
            if st["f_max"] is None or fec_dt > st["f_max"]:
                st["f_max"] = fec_dt
        if sub_val > st["max_sub"]:
            st["max_sub"] = sub_val
        if dd_val < st["min_dd"]:
            st["min_dd"] = dd_val
        st["sum_tp"] += tp_val
        if ord_mov == "SUBIÓ PRIMERO":
            st["subio_1ro"] += 1
        if sub_val >= 0.08:
            st["wins_8"] += 1
        if es_verde_limpia:
            st["verdes_limpias"] += 1
        if conf_val.startswith("SÍ"):
            st["en_confluencia"] = True
    return stats


def _aplicar_formulas_leyes_excel(wb, aprobadas_etapa2_set=None):
    aprobadas_etapa2_set = aprobadas_etapa2_set or set()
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
                    val_upd = re.sub(
                        r"(\$?[A-Z]+\$)(\d+)",
                        lambda m: f"{m.group(1)}{max_r_dyn}" if int(m.group(2)) > 100 else m.group(0),
                        val
                    )
                    ws_tmp.cell(r, c).value = val_upd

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

    headers_ab_ak = [
        (28, "Filtro Caída Libre"),
        (29, "Filtro Falso Verde"),
        (30, "Recurrencia Moneda"),
        (31, "Recurrencia >= 3 (Ley 1)"),
        (32, "Escalada Color (🟢->🟡->🔴)"),
        (33, "Clasificación Potencial Verde"),
        (34, "Entrega a Pre-Explosión (Ley 1)"),
        (35, "Confluencia Cazador + Pre-Exp"),
        (36, "Motivo / Diagnóstico 6 Leyes"),
        (37, "Ventana Tiempo Subida (Similitud)"),
    ]
    for col_idx, h_txt in headers_ab_ak:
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
        ws_reg.cell(r, 36, (
            f'=IF(G{r}="","",'
            f'IF(G{r}<>"VERDE","Etapa "&G{r}&" en embudo interno Cazador",'
            f'IF(AH{r}="DESCARTADA_MALEZA","Bloqueada: "&AC{r},'
            f'IF(AH{r}="RETENER_EN_CAZADOR","Potencial limpio pero falta Recurrencia >=3 o confirmación ROJA",'
            f'"Cumple Ley 1 completa (Potencial + Rep>=3 + Escalada ROJA 69.8% conv.) -> Pasar a Pre-Explosión"))))'
        ))
        ws_reg.cell(r, 37, (
            f'=IF(G{r}="","",'
            f'IF(AND(ISNUMBER(Q{r}),Q{r}>0),'
            f'IF(Q{r}<=48,"0-2 días",IF(Q{r}<=96,"2-4 días",IF(Q{r}<=144,"4-6 días",IF(Q{r}<=192,"6-8 días","8-10+ días")))),'
            f'IF(G{r}="ROJA","2-4 días",IF(G{r}="AMARILLA","4-6 días","6-8 días"))))'
        ))
        for c_i in range(28, 38):
            cell = ws_reg.cell(r, c_i)
            cell.font = FONT_BOLD if c_i in (33, 34, 35, 37) else FONT_BODY
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center" if c_i != 36 else "left", vertical="center")

    headers_r_v = [
        (18, "Recurrencia >= 3 (Ley 1)"),
        (19, "Escalada Color (🟢->🟡->🔴)"),
        (20, "Señales Verde Limpias"),
        (21, "Confluencia Pre-Exp"),
        (22, "Pase a Pre-Explosión Verde"),
    ]
    for col_idx, h_txt in headers_r_v:
        c = ws_mon.cell(4, col_idx, h_txt)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER

    stats_mon_map = _compilar_estadisticas_por_moneda(ws_reg, aprobadas_etapa2_set)

    for r in range(5, 505):
        mon_cell_val = ws_mon.cell(r, 2).value
        mon_key = str(mon_cell_val).strip().upper() if mon_cell_val else ""
        st_m = stats_mon_map.get(mon_key)

        ws_mon.cell(r, 1, f'=IF(B{r}="","",ROW()-4)')
        ws_mon.cell(r, 3, f'=IF(B{r}="","",COUNTIF(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}))')

        c_rep_mes = ws_mon.cell(r, 4, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$C$5:$C${max_r_dyn},"{mes_actual_str}"))')
        c_rep_mes.number_format = "#,##0"

        ws_mon.cell(r, 5, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE"))')
        ws_mon.cell(r, 6, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"AMARILLA"))')
        ws_mon.cell(r, 7, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"ROJA"))')

        c_pct_v = ws_mon.cell(r, 8, f'=IF(OR(B{r}="",C{r}=0),"",E{r}/C{r})')
        c_pct_v.number_format = "0.0%"

        c_f_ini = ws_mon.cell(r, 9, st_m["f_min"] if (st_m and st_m["f_min"]) else None)
        c_f_ini.number_format = "dd/mm/yyyy"

        c_f_ult = ws_mon.cell(r, 10, st_m["f_max"] if (st_m and st_m["f_max"]) else None)
        c_f_ult.number_format = "dd/mm/yyyy"

        c_max_sub = ws_mon.cell(r, 11, round(st_m["max_sub"], 4) if st_m else None)
        c_max_sub.number_format = "+0.00%;-0.00%;0.00%"

        c_min_dd = ws_mon.cell(r, 12, round(st_m["min_dd"], 4) if st_m else None)
        c_min_dd.number_format = "+0.00%;-0.00%;0.00%"

        ws_mon.cell(r, 13, f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(AVERAGEIFS(\'3_REGISTRO_MAESTRO\'!$Q$5:$Q${max_r_dyn},\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}),0))')
        ws_mon.cell(r, 14, f'=IF(OR(B{r}="",C{r}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$R$5:$R${max_r_dyn},"SUBIÓ PRIMERO"))')
        ws_mon.cell(r, 15, f'=IF(OR(B{r}="",C{r}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08"))')

        ws_mon.cell(r, 18, f'=IF(B{r}="","",IF(C{r}>=3,"SI","NO"))')
        ws_mon.cell(r, 19, f'=IF(B{r}="","",IF(G{r}>=1,"SI (ROJA)",IF(F{r}>=1,"PARCIAL (AMAR)","NO")))')
        ws_mon.cell(r, 20, f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$AG$5:$AG${max_r_dyn},"POTENCIAL_SUBIDA*"))')
        ws_mon.cell(r, 21, f'=IF(B{r}="","",IF(COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"SÍ*")>=1,"SÍ (65.5%)","NO"))')
        ws_mon.cell(r, 22, f'=IF(B{r}="","",IF(OR(COUNTIFS(\'2_RADAR_ACTIVO_IA\'!$A$5:$A$50,B{r},\'2_RADAR_ACTIVO_IA\'!$J$5:$J$50,"PRIORIDAD_ETAPA_2*")>0,AND(R{r}="SI",G{r}>=1),AND(R{r}="SI",LEFT(S{r},2)="SI",T{r}>=1)),"APROBADA_A_PRE_EXPLOSION",IF(AND(E{r}>=1,F{r}=0,G{r}=0,T{r}=0),"DESCARTADA_MALEZA","RETENER_EN_CAZADOR")))')
        for c_i in range(18, 23):
            cell = ws_mon.cell(r, c_i)
            cell.font = FONT_BOLD if c_i in (21, 22) else FONT_BODY
            cell.border = BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center")

    if "6_FILTRO_POTENCIAL_VERDE" not in wb.sheetnames:
        ws6 = wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")
    else:
        ws6 = wb["6_FILTRO_POTENCIAL_VERDE"]

    ws6.merge_cells("A1:F1")
    ws6.merge_cells("A2:F2")
    ws6["A1"] = "CAZADOR TÁCTICO • EMBUDO EXCLUYENTE 6 LEYES (100% PARTICIONADO)"
    ws6["A2"] = (
        f"Partición mutuamente excluyente sobre VERDE TOTAL (Suma Pasos 2 a 6 = 100,0%) | "
        f"Benchmarks: Rep>=3+Escalada {BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}% | "
        f"Confluencia {BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%"
    )
    for r_b in (1, 2):
        for c_b in range(1, 7):
            ws6.cell(r_b, c_b).fill = HDR_FILL if r_b == 1 else SUBHDR_FILL
    ws6["A1"].font = FONT_TITLE
    ws6["A2"].font = FONT_SUB

    for c_i, h_t in enumerate(["ETAPA DEL EMBUDO EXCLUYENTE", "SEÑALES", "% DEL UNIVERSO", "REBOTE >= +8% (REAL)", "BENCHMARK AUDITORÍA", "DESTINO OPERATIVO"], 1):
        c = ws6.cell(4, c_i, h_t)
        c.font = FONT_HDR
        c.fill = HDR_FILL
        c.border = BORDER

    filas6 = [
        [
            "1. VERDE TOTAL (Universo Bruto 100%)",
            f'=COUNTIF(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE")',
            '=IF(B5=0,0,B5/B5)',
            f'=IF(B5=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B5)',
            BENCHMARK_CONVERSION["VERDE_INICIAL_TODAS"] / 100.0,
            "Universo bruto detectado en Verde (Base 100%)",
            ACCENT_FILL
        ],
        [
            "2. PASO 1 • DESCARTADA_MALEZA (Caída / Falso Verde)",
            f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"DESCARTADA_MALEZA")',
            '=IF(B5=0,0,B6/B5)',
            f'=IF(B6=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"DESCARTADA_MALEZA",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B6)',
            BENCHMARK_CONVERSION["APARICION_SOLA_1"] / 100.0,
            "Bloqueada de raíz por Filtro Ley 1",
            RED_SOFT
        ],
        [
            "3. PASO 2 • RETENER (Sin Escalada ni Confluencia)",
            f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"NO")',
            '=IF(B5=0,0,B7/B5)',
            f'=IF(B7=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"NO",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B7)',
            BENCHMARK_CONVERSION["SIN_ESCALADA_NO"] / 100.0,
            "En espera de recurrencia o confirmación",
            AMBER_SOFT
        ],
        [
            "4. PASO 3 • CONFLUENCIA PRE-EXP (En Maduración / Rep<3)",
            f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"SÍ*")',
            '=IF(B5=0,0,B8/B5)',
            f'=IF(B8=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"SÍ*",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B8)',
            BENCHMARK_CONVERSION["CONFLUENCIA_CAZADOR_PRE"] / 100.0,
            "Detectada en ambos radares; aguarda escalada",
            BLUE_SOFT
        ],
        [
            "5. PASO 4 • ESCALADA EN CURSO (🟢->🟡 o Rep<3)",
            f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"<>NO (SOLO VERDE)")',
            '=IF(B5=0,0,B9/B5)',
            f'=IF(B9=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"RETENER_EN_CAZADOR",\'3_REGISTRO_MAESTRO\'!$AF$5:$AF${max_r_dyn},"<>NO (SOLO VERDE)",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B9)',
            BENCHMARK_CONVERSION["ESCALADA_COLOR_SI"] / 100.0,
            "Momentum iniciado; falta completar Rep>=3 + ROJO",
            AMBER_SOFT
        ],
        [
            "6. PASO 5 • APROBADA_A_PRE_EXPLOSION (Rep>=3 + ROJO)",
            f'=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"APROBADA_A_PRE_EXPLOSION")',
            '=IF(B5=0,0,B10/B5)',
            f'=IF(B10=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$AH$5:$AH${max_r_dyn},"APROBADA_A_PRE_EXPLOSION",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B10)',
            BENCHMARK_CONVERSION["RECURRENCIA_3_MAS_ESCALADA"] / 100.0,
            "Filtro Elite Final: Pasa a Pre-Explosión Verde",
            GREEN_SOFT
        ],
        [
            "TOTAL CONTROL EMBUDO EXCLUYENTE (Pasos 2 a 6)",
            '=SUM(B6:B10)',
            '=SUM(C6:C10)',
            '=IF(B11=0,0,COUNTIFS(\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE",\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08")/B11)',
            BENCHMARK_CONVERSION["VERDE_INICIAL_TODAS"] / 100.0,
            "Verificación matemática exacta (Suma = 100,0%)",
            ACCENT_FILL
        ],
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
            col_idx = col[0].column
            col_letter = get_column_letter(col_idx)
            max_len = 12
            for cell in col[:80]:
                val = str(cell.value or "")
                if not val.startswith("="):
                    max_len = max(max_len, min(48, len(val) + 3))
            ws.column_dimensions[col_letter].width = max_len


def _construir_mapa_cache_formulas(wb, stats_mon_map):
    """Calcula en Python los resultados cacheados para que pandas/openpyxl data_only=True no muestren 0."""
    ws_res = wb["1_RESUMEN_MENSUAL_IA"]
    ws_reg = wb["3_REGISTRO_MAESTRO"]
    ws_mon = wb["4_RANKING_MONEDAS"]

    cache = {
        "1_RESUMEN_MENSUAL_IA": {},
        "3_REGISTRO_MAESTRO": {},
        "4_RANKING_MONEDAS": {},
        "6_FILTRO_POTENCIAL_VERDE": {},
    }

    filas = []
    for r in range(5, ws_reg.max_row + 1):
        mon = str(ws_reg.cell(r, 6).value or "").strip().upper()
        if not mon:
            continue
        fec_dt = _parsear_fecha_excel(ws_reg.cell(r, 2).value)
        per = fec_dt.strftime("%Y-%m")
        cat = str(ws_reg.cell(r, 7).value or "VERDE").strip().upper()
        p_ini = ws_reg.cell(r, 9).value
        p_max = ws_reg.cell(r, 14).value
        sub_raw = ws_reg.cell(r, 15).value
        if isinstance(sub_raw, (int, float)):
            sub_val = float(sub_raw)
        elif isinstance(p_ini, (int, float)) and isinstance(p_max, (int, float)) and float(p_ini) > 0:
            sub_val = round((float(p_max) - float(p_ini)) / float(p_ini), 6)
            cache["3_REGISTRO_MAESTRO"][f"O{r}"] = sub_val
        else:
            sub_val = 0.0
        cache["3_REGISTRO_MAESTRO"][f"C{r}"] = per

        dd_raw = ws_reg.cell(r, 16).value
        dd_val = float(dd_raw) if isinstance(dd_raw, (int, float)) else 0.0
        tp_raw = ws_reg.cell(r, 17).value
        tp_val = float(tp_raw) if isinstance(tp_raw, (int, float)) else 0.0
        ord_mov = str(ws_reg.cell(r, 18).value or "").strip().upper()
        j_val = float(ws_reg.cell(r, 10).value) if isinstance(ws_reg.cell(r, 10).value, (int, float)) else 0.0
        k_val = float(ws_reg.cell(r, 11).value) if isinstance(ws_reg.cell(r, 11).value, (int, float)) else 0.0
        l_val = float(ws_reg.cell(r, 12).value) if isinstance(ws_reg.cell(r, 12).value, (int, float)) else 0.0
        res_aud = str(ws_reg.cell(r, 24).value or "").strip()
        paso_pre = str(ws_reg.cell(r, 25).value or "").strip()
        conf_val = str(ws_reg.cell(r, 35).value or "").strip()

        filas.append({
            "mon": mon, "per": per, "cat": cat, "sub": sub_val, "dd": dd_val,
            "tp": tp_val, "ord": ord_mov, "j": j_val, "k": k_val, "l": l_val,
            "res": res_aud, "paso_pre": paso_pre, "conf": conf_val
        })

    rep_por_mon = Counter(x["mon"] for x in filas)
    cats_por_mon = {}
    for x in filas:
        cats_por_mon.setdefault(x["mon"], set()).add(x["cat"])

    for x in filas:
        caida = ("INVALIDADA" in x["res"].upper()) or (x["dd"] <= -0.07) or (x["j"] <= -0.04 and x["ord"] == "CAYÓ PRIMERO")
        falso_v = caida or (x["cat"] == "VERDE" and x["ord"] == "CAYÓ PRIMERO" and x["dd"] <= -0.035) or (x["cat"] == "VERDE" and x["ord"] == "LATERAL" and x["sub"] < 0.04)
        esc = "SI" if "ROJA" in cats_por_mon.get(x["mon"], set()) else ("PARCIAL" if "AMARILLA" in cats_por_mon.get(x["mon"], set()) else "NO")
        x["esc"] = esc
        if x["cat"] != "VERDE":
            x["ah"] = "NO_APLICA_ETAPA"
        elif falso_v:
            x["ah"] = "DESCARTADA_MALEZA"
        elif rep_por_mon[x["mon"]] >= 3 and esc == "SI":
            x["ah"] = "APROBADA_A_PRE_EXPLOSION"
        else:
            x["ah"] = "RETENER_EN_CAZADOR"

    for r in range(11, 17):
        per_cell = str(ws_res.cell(r, 1).value or "").strip()
        if re.match(r"^\d{4}-\d{2}$", per_cell):
            sub_p = [x for x in filas if x["per"] == per_cell]
            n_tot = len(sub_p)
            n_v = sum(1 for x in sub_p if x["cat"] == "VERDE")
            n_a = sum(1 for x in sub_p if x["cat"] == "AMARILLA")
            n_r = sum(1 for x in sub_p if x["cat"] == "ROJA")
            n_8 = sum(1 for x in sub_p if x["sub"] >= 0.08)
            n_pre = sum(1 for x in sub_p if x["paso_pre"].startswith("SÍ"))
            cache["1_RESUMEN_MENSUAL_IA"][f"C{r}"] = n_tot
            cache["1_RESUMEN_MENSUAL_IA"][f"D{r}"] = n_v
            cache["1_RESUMEN_MENSUAL_IA"][f"E{r}"] = n_a
            cache["1_RESUMEN_MENSUAL_IA"][f"F{r}"] = n_r
            cache["1_RESUMEN_MENSUAL_IA"][f"G{r}"] = round(n_v / n_tot, 6) if n_tot else 0
            cache["1_RESUMEN_MENSUAL_IA"][f"H{r}"] = round(sum(x["sub"] for x in sub_p) / n_tot, 6) if n_tot else 0
            cache["1_RESUMEN_MENSUAL_IA"][f"I{r}"] = round(sum(x["dd"] for x in sub_p) / n_tot, 6) if n_tot else 0
            cache["1_RESUMEN_MENSUAL_IA"][f"J{r}"] = round(sum(x["tp"] for x in sub_p) / n_tot, 4) if n_tot else 0
            cache["1_RESUMEN_MENSUAL_IA"][f"K{r}"] = round(sum(1 for x in sub_p if x["ord"] == "SUBIÓ PRIMERO") / n_tot, 6) if n_tot else 0
            cache["1_RESUMEN_MENSUAL_IA"][f"L{r}"] = round(sum(x["k"] for x in sub_p) / n_tot, 4) if n_tot else 0
            cache["1_RESUMEN_MENSUAL_IA"][f"M{r}"] = round(sum(x["l"] for x in sub_p) / n_tot, 4) if n_tot else 0
            cache["1_RESUMEN_MENSUAL_IA"][f"N{r}"] = n_8
            cache["1_RESUMEN_MENSUAL_IA"][f"O{r}"] = round(n_8 / n_tot, 6) if n_tot else 0
            cache["1_RESUMEN_MENSUAL_IA"][f"P{r}"] = n_pre

    if str(ws_res.cell(17, 1).value or "").strip().startswith("ACUM"):
        n_tot = len(filas)
        n_v = sum(1 for x in filas if x["cat"] == "VERDE")
        n_a = sum(1 for x in filas if x["cat"] == "AMARILLA")
        n_r = sum(1 for x in filas if x["cat"] == "ROJA")
        n_8 = sum(1 for x in filas if x["sub"] >= 0.08)
        n_pre = sum(1 for x in filas if x["paso_pre"].startswith("SÍ"))
        cache["1_RESUMEN_MENSUAL_IA"]["C17"] = n_tot
        cache["1_RESUMEN_MENSUAL_IA"]["D17"] = n_v
        cache["1_RESUMEN_MENSUAL_IA"]["E17"] = n_a
        cache["1_RESUMEN_MENSUAL_IA"]["F17"] = n_r
        cache["1_RESUMEN_MENSUAL_IA"]["G17"] = round(n_v / n_tot, 6) if n_tot else 0
        cache["1_RESUMEN_MENSUAL_IA"]["N17"] = n_8
        cache["1_RESUMEN_MENSUAL_IA"]["O17"] = round(n_8 / n_tot, 6) if n_tot else 0
        cache["1_RESUMEN_MENSUAL_IA"]["P17"] = n_pre

    verdes = [x for x in filas if x["cat"] == "VERDE"]
    tot_v = len(verdes)
    p1 = [x for x in verdes if x["ah"] == "DESCARTADA_MALEZA"]
    p2 = [x for x in verdes if x["ah"] == "RETENER_EN_CAZADOR" and x["esc"] == "NO" and not x["conf"].startswith("SÍ")]
    p3 = [x for x in verdes if x["ah"] == "RETENER_EN_CAZADOR" and x["esc"] == "NO" and x["conf"].startswith("SÍ")]
    p4 = [x for x in verdes if x["ah"] == "RETENER_EN_CAZADOR" and x["esc"] != "NO"]
    p5 = [x for x in verdes if x["ah"] == "APROBADA_A_PRE_EXPLOSION"]

    for idx_b, grp in enumerate([verdes, p1, p2, p3, p4, p5], 5):
        cnt = len(grp)
        w8 = sum(1 for x in grp if x["sub"] >= 0.08)
        cache["6_FILTRO_POTENCIAL_VERDE"][f"B{idx_b}"] = cnt
        cache["6_FILTRO_POTENCIAL_VERDE"][f"C{idx_b}"] = round(cnt / tot_v, 6) if tot_v else 0
        cache["6_FILTRO_POTENCIAL_VERDE"][f"D{idx_b}"] = round(w8 / cnt, 6) if cnt else 0
    sum_b = len(p1) + len(p2) + len(p3) + len(p4) + len(p5)
    w8_tot = sum(1 for x in verdes if x["sub"] >= 0.08)
    cache["6_FILTRO_POTENCIAL_VERDE"]["B11"] = sum_b
    cache["6_FILTRO_POTENCIAL_VERDE"]["C11"] = round(sum_b / tot_v, 6) if tot_v else 0
    cache["6_FILTRO_POTENCIAL_VERDE"]["D11"] = round(w8_tot / sum_b, 6) if sum_b else 0

    mes_act = ahora_art().strftime("%Y-%m")
    for r in range(5, 505):
        mon = str(ws_mon.cell(r, 2).value or "").strip().upper()
        if not mon or mon not in stats_mon_map:
            continue
        st = stats_mon_map[mon]
        rep = st["rep"]
        rep_m = sum(1 for x in filas if x["mon"] == mon and x["per"] == mes_act)
        esc_lbl = "SI (ROJA)" if st["rojas"] >= 1 else ("PARCIAL (AMAR)" if st["amarillas"] >= 1 else "NO")
        pase_lbl = "APROBADA_A_PRE_EXPLOSION" if (st["aprobada_ia"] or (rep >= 3 and st["rojas"] >= 1) or (rep >= 3 and esc_lbl.startswith("SI") and st["verdes_limpias"] >= 1)) else (
            "DESCARTADA_MALEZA" if (st["verdes"] >= 1 and st["amarillas"] == 0 and st["rojas"] == 0 and st["verdes_limpias"] == 0) else "RETENER_EN_CAZADOR"
        )
        cache["4_RANKING_MONEDAS"][f"A{r}"] = r - 4
        cache["4_RANKING_MONEDAS"][f"C{r}"] = rep
        cache["4_RANKING_MONEDAS"][f"D{r}"] = rep_m
        cache["4_RANKING_MONEDAS"][f"E{r}"] = st["verdes"]
        cache["4_RANKING_MONEDAS"][f"F{r}"] = st["amarillas"]
        cache["4_RANKING_MONEDAS"][f"G{r}"] = st["rojas"]
        cache["4_RANKING_MONEDAS"][f"H{r}"] = round(st["verdes"] / rep, 6) if rep else 0
        cache["4_RANKING_MONEDAS"][f"M{r}"] = round(st["sum_tp"] / rep, 2) if rep else 0
        cache["4_RANKING_MONEDAS"][f"N{r}"] = st["subio_1ro"]
        cache["4_RANKING_MONEDAS"][f"O{r}"] = st["wins_8"]
        cache["4_RANKING_MONEDAS"][f"R{r}"] = "SI" if rep >= 3 else "NO"
        cache["4_RANKING_MONEDAS"][f"S{r}"] = esc_lbl
        cache["4_RANKING_MONEDAS"][f"T{r}"] = st["verdes_limpias"]
        cache["4_RANKING_MONEDAS"][f"U{r}"] = "SÍ (65.5%)" if st["en_confluencia"] else "NO"
        cache["4_RANKING_MONEDAS"][f"V{r}"] = pase_lbl

    return cache


def _inyectar_cache_xml(xlsx_path, cache_map):
    if not xlsx_path or not os.path.exists(xlsx_path) or not cache_map:
        return
    tmp_zip = f"{xlsx_path}.tmp"
    ns_main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns_rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    try:
        with zipfile.ZipFile(xlsx_path, 'r') as zin:
            wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
            rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
            rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}
            sheet_to_path = {}
            for sh in wb_xml.findall(f".//{{{ns_main}}}sheet"):
                name = sh.attrib["name"]
                rid = sh.attrib[f"{{{ns_rel}}}id"]
                target = rid_to_target.get(rid, "").lstrip("/")
                if not target.startswith("xl/"):
                    target = "xl/" + target
                sheet_to_path[target] = name

            with zipfile.ZipFile(tmp_zip, 'w', zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    if item.filename in sheet_to_path and sheet_to_path[item.filename] in cache_map:
                        sh_cache = cache_map[sheet_to_path[item.filename]]
                        if sh_cache:
                            ET.register_namespace("", ns_main)
                            root = ET.fromstring(data)
                            for c in root.findall(f".//{{{ns_main}}}c"):
                                coord = c.attrib.get("r")
                                if coord in sh_cache and sh_cache[coord] is not None:
                                    val = sh_cache[coord]
                                    f_el = c.find(f"{{{ns_main}}}f")
                                    if f_el is not None:
                                        v_el = c.find(f"{{{ns_main}}}v")
                                        if v_el is None:
                                            v_el = ET.SubElement(c, f"{{{ns_main}}}v")
                                        if isinstance(val, (int, float)):
                                            c.attrib.pop("t", None)
                                            v_el.text = str(val)
                                        else:
                                            c.attrib["t"] = "str"
                                            v_el.text = str(val)
                            data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
                    zout.writestr(item, data)
        os.replace(tmp_zip, xlsx_path)
    except Exception as e:
        log.warning(f"Aviso inyectando caché XML: {e}")
        if os.path.exists(tmp_zip):
            os.remove(tmp_zip)


def _recalcular_cache_excel(filepath, cache_map=None):
    if not filepath or not os.path.exists(filepath):
        return
    if cache_map:
        _inyectar_cache_xml(filepath, cache_map)
    soffice_bin = shutil.which("libreoffice") or shutil.which("soffice")
    if not soffice_bin:
        return
    tmp_dir = f"_tmp_calc_{int(time.time())}"
    try:
        os.makedirs(tmp_dir, exist_ok=True)
        subprocess.run(
            [soffice_bin, "--headless", "--convert-to", "xlsx", "--outdir", tmp_dir, filepath],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=45,
            check=False,
        )
        recalc_path = os.path.join(tmp_dir, os.path.basename(filepath))
        if os.path.exists(recalc_path) and os.path.getsize(recalc_path) > 0:
            shutil.move(recalc_path, filepath)
    except Exception as e:
        log.warning(f"Aviso recálculo caché Excel: {e}")
    finally:
        if os.path.exists(tmp_dir):
            shutil.rmtree(tmp_dir, ignore_errors=True)


def generar_excel_tactico(hist_comp, reporte_ia):
    base_source = None
    for candidate in [EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE, PRECISION_V3_FILE]:
        if candidate and os.path.exists(candidate):
            base_source = candidate
            break

    if base_source:
        wb = openpyxl.load_workbook(base_source)
        required_sheets = {
            "1_RESUMEN_MENSUAL_IA",
            "2_RADAR_ACTIVO_IA",
            "3_REGISTRO_MAESTRO",
            "4_RANKING_MONEDAS",
            "5_AUDITORIA_SETUPS",
        }
        if not required_sheets.issubset(set(wb.sheetnames)):
            wb = _crear_libro_base_desde_cero()
    else:
        wb = _crear_libro_base_desde_cero()

    ws_res = wb["1_RESUMEN_MENSUAL_IA"]
    ws_rad = wb["2_RADAR_ACTIVO_IA"]
    ws_reg = wb["3_REGISTRO_MAESTRO"]
    ws_mon = wb["4_RANKING_MONEDAS"]
    ws_aud = wb["5_AUDITORIA_SETUPS"]

    aprobadas_etapa2_set = {
        str(x.get("ticker", "")).strip().upper()
        for x in reporte_ia.get("ranking_prioridad_etapa2", [])
        if x.get("ticker")
    }

    act_list = reporte_ia.get("senales_activas_evaluadas", [])
    ws_rad["A2"] = (
        f"Diagnóstico Global IA ({reporte_ia.get('actualizado_art', '')}): "
        f"{reporte_ia.get('diagnostico_global', '')}"
    )
    max_rad_rows = max(45, ws_rad.max_row - 4)
    for idx in range(max_rad_rows):
        r = 5 + idx
        if idx < len(act_list):
            a = act_list[idx]
            ws_rad.cell(r, 1).value = a["ticker"]
            ws_rad.cell(r, 2).value = a["etapa_actual"]
            c_bl = ws_rad.cell(r, 3, round(float(a["blindaje_pct"]) / 100.0, 4))
            c_bl.number_format = "0.0%"
            c_pi = ws_rad.cell(r, 4, float(a["precio_inicio"]))
            c_pa = ws_rad.cell(r, 5, float(a["precio_actual"]))
            c_pi.number_format = "$#,##0.00000"
            c_pa.number_format = "$#,##0.00000"
            c_vr = ws_rad.cell(r, 6, f"=IF(D{r}>0,(E{r}-D{r})/D{r},0)")
            c_vr.number_format = "+0.00%;-0.00%;0.00%"
            ws_rad.cell(r, 7).value = a["estructura_1d"]
            ws_rad.cell(r, 8).value = a.get("etiqueta_tiempo") or a.get("ventana_dias") or a["fib_tag"]
            c_st = ws_rad.cell(r, 9, round(float(a["stop_sugerido_pct"]) / 100.0, 4))
            c_st.number_format = "0.0%"
            ws_rad.cell(r, 10).value = a["accion_matriz"]
            ws_rad.cell(r, 11).value = a["dictamen_ia"]
        else:
            for c_i in range(1, 12):
                ws_rad.cell(r, c_i).value = None

    rows_to_delete = []
    for r in range(5, ws_reg.max_row + 1):
        mon_val = ws_reg.cell(r, 6).value
        if mon_val and es_moneda_excluida(str(mon_val)):
            rows_to_delete.append(r)
    for r_del in reversed(rows_to_delete):
        ws_reg.delete_rows(r_del, 1)

    existing_by_key = {}
    last_used_row = 4
    for r in range(5, ws_reg.max_row + 1):
        fec = ws_reg.cell(r, 2).value
        mon = ws_reg.cell(r, 6).value
        if fec and mon:
            fec_dt = _parsear_fecha_excel(fec)
            ws_reg.cell(r, 2).value = fec_dt
            ws_reg.cell(r, 2).number_format = "dd/mm/yyyy"
            key = (fec_dt.strftime("%Y-%m-%d"), str(mon).strip().upper())
            existing_by_key[key] = r
            if r > last_used_row:
                last_used_row = r

    next_row = last_used_row + 1
    hora_actual = ahora_art().strftime("%H:%M")

    registros_ord = sorted(
        hist_comp.values(),
        key=lambda x: (_parsear_fecha_excel(x.get("fecha_deteccion", ahora_art().strftime("%Y-%m-%d"))).strftime("%Y-%m-%d"), x.get("etapa_max", 1))
    )

    for reg in registros_ord:
        fecha = str(reg.get("fecha_deteccion") or ahora_art().strftime("%Y-%m-%d"))[:10].strip()
        moneda = str(reg.get("ticker") or (reg.get("symbol", "")[:-4] if str(reg.get("symbol", "")).endswith("USDT") else reg.get("symbol", ""))).strip().upper()
        if not moneda or not fecha or es_moneda_excluida(moneda):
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
            if p_ini > 0 and ws_reg.cell(r, 9).value is None:
                ws_reg.cell(r, 9).value = p_ini
            prev_pmax = ws_reg.cell(r, 14).value
            if p_max > 0 and (prev_pmax is None or float(prev_pmax) < p_max):
                ws_reg.cell(r, 14).value = p_max
            if cat == "ROJA" or ws_reg.cell(r, 7).value is None:
                ws_reg.cell(r, 7).value = cat
            if etapa_lbl and ws_reg.cell(r, 8).value is None:
                ws_reg.cell(r, 8).value = etapa_lbl
            if ws_reg.cell(r, 16).value is None and max_dd != 0:
                ws_reg.cell(r, 16).value = max_dd
            if t_pico > 0 and (ws_reg.cell(r, 17).value is None or float(ws_reg.cell(r, 17).value or 0) == 0):
                ws_reg.cell(r, 17).value = t_pico
            if ret_24h is not None and ws_reg.cell(r, 19).value is None:
                ws_reg.cell(r, 19).value = ret_24h
            if ret_48h is not None and ws_reg.cell(r, 20).value is None:
                ws_reg.cell(r, 20).value = ret_48h
            if reg.get("estructura_1d") and ws_reg.cell(r, 21).value is None:
                ws_reg.cell(r, 21).value = reg.get("estructura_1d")
            if reg.get("fib_tag") and ws_reg.cell(r, 22).value is None:
                ws_reg.cell(r, 22).value = reg.get("fib_tag")
            if reg.get("rsi_1h") is not None and ws_reg.cell(r, 23).value is None:
                ws_reg.cell(r, 23).value = reg.get("rsi_1h")
            res_celda = str(ws_reg.cell(r, 24).value or "").strip()
            if res_aud and (
                not res_celda
                or res_aud == "REBOTE_EXITOSO (>=+8%)"
                or (res_aud == "AVANCE_MODERADO (+4% a +8%)" and res_celda in ("EN_MADURACION (<=3d)", "LATERAL_SIN_IMPULSO", "INVALIDADA (<-7%)"))
            ):
                ws_reg.cell(r, 24).value = res_aud
            if cat == "ROJA":
                ws_reg.cell(r, 25).value = "SÍ (Pre-Exp)"
            elif res_aud == "REBOTE_EXITOSO (>=+8%)" and (not ws_reg.cell(r, 25).value or ws_reg.cell(r, 25).value == "NO"):
                ws_reg.cell(r, 25).value = "SÍ (Ganadoras)"
            ws_reg.cell(r, 35).value = conf_txt
        else:
            r = next_row
            next_row += 1
            existing_by_key[key] = r

            for c_style in range(1, 28):
                src_c = ws_reg.cell(5, c_style)
                dst_c = ws_reg.cell(r, c_style)
                if src_c.has_style and r > 5:
                    dst_c.font = copy.copy(src_c.font)
                    dst_c.alignment = copy.copy(src_c.alignment)
                    dst_c.border = copy.copy(src_c.border)
                    dst_c.number_format = src_c.number_format
                    if c_style in (1, 3, 4, 15) and src_c.fill:
                        dst_c.fill = copy.copy(src_c.fill)

            ws_reg.cell(r, 1).value = f'=IF(F{r}="","",ROW()-4)'
            c_fec = ws_reg.cell(r, 2, fecha_dt)
            c_fec.number_format = "dd/mm/yyyy"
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
            ws_reg.cell(r, 27).value = "Bot Cazador Táctico"
            ws_reg.cell(r, 35).value = conf_txt

    ws_mon["A1"] = "CAZADOR TÁCTICO • RANKING MAESTRO DE MONEDAS ÚNICAS (ACUMULADO HISTÓRICO)"
    counts = Counter(k[1] for k in existing_by_key.keys() if not es_moneda_excluida(k[1]))
    ranked_coins = sorted(counts.keys(), key=lambda c: (-counts[c], c))
    for idx in range(500):
        r = 5 + idx
        ws_mon.cell(r, 2).value = ranked_coins[idx] if idx < len(ranked_coins) else None

    _aplicar_formulas_leyes_excel(wb, aprobadas_etapa2_set)

    total_unif = len(existing_by_key)
    total_fmt = f"{total_unif:,}".replace(",", ".")
    total_radar = sum(int(st.get("cantidad", 0)) for st in reporte_ia.get("auditoria_por_etapa", []) if int(st.get("cantidad", 0)) < total_unif)
    total_radar_fmt = f"{total_radar:,}".replace(",", ".") if total_radar > 0 else total_fmt

    fechas_reg = sorted(k[0] for k in existing_by_key.keys() if k[0])
    if fechas_reg:
        try:
            f_ini_fmt = datetime.strptime(fechas_reg[0], "%Y-%m-%d").strftime("%d/%m/%Y")
        except ValueError:
            f_ini_fmt = fechas_reg[0]
        try:
            f_fin_fmt = datetime.strptime(fechas_reg[-1], "%Y-%m-%d").strftime("%d/%m/%Y")
        except ValueError:
            f_fin_fmt = fechas_reg[-1]
    else:
        f_ini_fmt = "-"
        f_fin_fmt = "-"

    ws_res["A2"] = (
        f"Consolidación automática de '3_REGISTRO_MAESTRO' ({total_fmt} señales únicas). "
        "Cambiá el período en B4 para inspeccionar cualquier mes en tiempo real."
    )
    ws_reg["A2"] = (
        f"Base única consolidada y deduplicada ({f_ini_fmt} al {f_fin_fmt} • "
        f"{total_fmt} señales únicas). Incluye columnas Ley 1 + Ventana Tiempo Similitud (AB:AK)."
    )
    ws_aud["A2"] = (
        f"Combina la calibración oficial del bot (Tabla 1) con el conteo dinámico en vivo sobre las "
        f"{total_fmt} señales del Registro Maestro (Tabla 2)."
    )
    ws_aud["A4"] = f"1. CALIBRACIÓN ESTADÍSTICA DEL BOT (SUBSET CON ETAPA DE RADAR: {total_radar_fmt} SEÑALES)"
    ws_aud["A13"] = f"2. DISTRIBUCIÓN DINÁMICA POR RESULTADO AUDITADO (SOBRE TOTAL UNIFICADO DE {total_fmt} SEÑALES)"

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

    stats_mon_map = _compilar_estadisticas_por_moneda(ws_reg, aprobadas_etapa2_set)
    cache_map = _construir_mapa_cache_formulas(wb, stats_mon_map)

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True

    wb.save(EXCEL_TACTICO_FILE)
    _recalcular_cache_excel(EXCEL_TACTICO_FILE, cache_map)
    if MAESTRO_BASE_FILE and MAESTRO_BASE_FILE != EXCEL_TACTICO_FILE:
        shutil.copy2(EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE)
    return EXCEL_TACTICO_FILE


def generar_grafico_bloque(items, titulo_graf, subtitulo_graf, filename):
    if not items:
        return None
    sims = [f"[{'*' * i['estrellas'] if i['estrellas'] > 0 else '-'}]{i['base']}\n({i.get('ventana_dias', '4-6d')})" for i in items]
    probs = [i['probabilidad_pct'] for i in items]
    cols = [i['color_hex'] for i in items]
    ests = [i['estrellas'] for i in items]

    fig, ax = plt.subplots(figsize=(9.2, 4.4), facecolor='#0b132b')
    ax.set_facecolor('#0b132b')
    bars = ax.bar(sims, probs, color=cols, width=0.46, zorder=3)
    ax.grid(True, color='#1e293b', linewidth=0.8, zorder=1)
    ax.set_ylim(0, 122)
    for sp in ['top', 'right', 'left', 'bottom']:
        ax.spines[sp].set_visible(False)
    ax.tick_params(left=False, labelleft=False, bottom=False)
    ax.tick_params(axis='x', colors='white', labelsize=8.8)

    for bar, it, pr, col, est in zip(bars, items, probs, cols, ests):
        yv, xv = bar.get_height(), bar.get_x() + bar.get_width() / 2.0
        if est > 0:
            bar.set_edgecolor('#ffd700' if est >= 2 else '#ffffff')
            bar.set_linewidth(2.2)
            ax.text(xv, yv + 3.0, f"{'*' * est}\n{pr}%", ha='center', va='bottom', color='#ffd700' if est >= 2 else '#ffffff', fontweight='bold', fontsize=9)
        else:
            ax.text(xv, yv + 2.5, f"{pr}%", ha='center', va='bottom', color=col, fontweight='bold', fontsize=8.5)
        ax.plot(xv, max(yv / 2.0, 14), marker='o', markersize=17, markerfacecolor='#0f172a', markeredgecolor='#ffd700' if est >= 2 else ('#ffffff' if est == 1 else col), markeredgewidth=2.0 if est > 0 else 1.5, zorder=4)
        ax.text(xv, max(yv / 2.0, 14), it['base'][:5], ha='center', va='center', color='white', fontsize=6.5, fontweight='bold', zorder=5)

    plt.title(titulo_graf, loc='left', color='#ffab00', fontsize=11, fontweight='bold', pad=12)
    ax.text(0.0, 1.02, subtitulo_graf, transform=ax.transAxes, color='#94a3b8', fontsize=8.3)
    plt.tight_layout()
    plt.savefig(filename, dpi=300, facecolor=fig.get_facecolor())
    plt.close()
    return filename


def _dividir_mensaje_telegram(texto, limite=4000):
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


def enviar_texto_telegram(texto):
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


def enviar_telegram_documento(doc_path, caption_text):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(doc_path):
        return False
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    payload = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption_text[:1020], "parse_mode": "HTML"}
    if TELEGRAM_TOPIC_ID.isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        with open(doc_path, 'rb') as doc:
            res = requests.post(url, data=payload, files={"document": doc}, timeout=45).json()
            if not res.get("ok") and "thread not found" in str(res.get("description", "")).lower():
                payload.pop("message_thread_id", None)
                doc.seek(0)
                res = requests.post(url, data=payload, files={"document": doc}, timeout=45).json()
            return bool(res.get("ok"))
    except Exception as e:
        log.error(f"Error enviando documento Telegram: {e}")
        return False


def enviar_alerta_posta(al, dt_art):
    sim, mkt, tec, etapa = al['base'], al['mkt'], al['tec'], al['etapa']
    uid = int(time.time() * 1000) + random.randint(1, 9999)
    u_ia = f"{BASE_URL_NETLIFY}/?coin={sim}&price={mkt['precio_f']}&change={mkt['cambio_f']}&high={mkt['high_f']}&low={mkt['low_f']}&v={sim}_{uid}"
    u_tr = f"https://www.binance.com/es/trade/{sim}_USDT"
    conf_badge = f" | 🔥 CONFLUENCIA ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)" if al.get("en_confluencia") else ""
    tiempo_badge = f" | ⏱️ {al.get('ventana_tiempo', '2-4 días')}"
    rep_txt = f"Rep: {al.get('rep', 1)}{conf_badge}{tiempo_badge}"
    if etapa == 2:
        titulo = "🚨 <b>POSTA ETAPA 1 • AMARILLO (FILTRO HISTORIAL OK ⭐⭐)</b>"
        desc = f"superó la auditoría de historial (<b>Potencial Verde Confirmado</b>) desde {al['fecha_corta']} @ <code>{formatear_precio(al['p_ini'])}</code>."
    else:
        titulo = "🛡️ <b>CONFIRMACIÓN ROJO (⭐⭐⭐) • EVALUADA POR IA</b>"
        desc = "confirmó compresión + Order Book + liquidez real y queda sometida a evaluación del Asistente IA."
    msg = (
        f"{titulo}\n📅 <code>{dt_art.strftime('%Y-%m-%d %H:%M ART')}</code>\n\n"
        f"⚡ <b>{sim}</b> ({rep_txt}) {desc}\n"
        f"• <b>Actual:</b> <code>{formatear_precio(al['p_act'])}</code> (<b>{al['var_seq']:+.2f}%</b> vs inicio)\n"
        f"• <b>Técnico:</b> <code>{tec['estructura_1d']} | {tec.get('fib_tag', '')} | 1h: {tec['var_1h']:+.2f}% | RSI: {tec['rsi_1h']}</code>\n"
        f"• <b>Dictamen:</b> <i>{html.escape(al.get('motivo', ''))}</i>\n"
        f"└ <a href=\"{html.escape(u_ia)}\">📊 Resumen IA</a> | <a href=\"{html.escape(u_tr)}\">🔶 Tradear</a>"
    )
    enviar_texto_telegram(msg)


def enviar_bloque_posta(num_bloque, titulo_bloque, items, msg_vacio, dt_art, dictamen=""):
    fecha_str = dt_art.strftime('%Y-%m-%d %H:%M ART')
    if not items:
        txt = f"🔥 <b>CAZADOR TÁCTICO + 6 LEYES IA ({num_bloque}/3)</b>\n{titulo_bloque}\n📅 <code>{fecha_str}</code>\n"
        if dictamen:
            txt += f"🧠 <i>{html.escape(dictamen)}</i>\n"
        txt += f"\n⏳ <i>{html.escape(msg_vacio)}</i>"
        enviar_texto_telegram(txt)
        return

    fname = f"posta_bloque_{num_bloque}.png"
    generar_grafico_bloque(
        items,
        f"ETAPA 1 • CAZADOR TACTICO + SIMILITUD TEMPORAL ({num_bloque}/3)",
        f"Fecha: {fecha_str} | Rojo Comprimido (2-4d) vs Programación Semanal Verde (4-8d)",
        fname
    )

    msg = f"🔥 <b>CAZADOR TÁCTICO + 6 LEYES IA ({num_bloque}/3)</b>\n{titulo_bloque}\n📅 <code>{fecha_str}</code>\n"
    if dictamen:
        msg += f"🧠 <i>{html.escape(dictamen)}</i>\n"
    msg += "\n"

    for it in items:
        sim, est = it["base"], int(it["estrellas"])
        uid = int(time.time() * 1000) + random.randint(1, 9999)
        u_ia = f"{BASE_URL_NETLIFY}/?coin={sim}&price={it['precio_f']}&change={it['cambio_f']}&high={it['high_f']}&low={it['low_f']}&v={sim}_{uid}"
        u_tr = f"https://www.binance.com/es/trade/{sim}_USDT"
        mot = html.escape(it.get("motivo_ia", ""))
        rep_b = it.get("rep_efectiva", 1)
        conv_b = it.get("prob_conv_est", 43.2)
        tiempo_b = it.get("etiqueta_tiempo", "📅 Semanal (4-6d)")
        uso_b = it.get("uso_operativo", "")
        conf_b = " | 🔥 CONFLUENCIA" if it.get("en_confluencia") else ""

        if est > 0:
            msg += (
                f"{'⭐'*est} <b>{sim} [Blindaje: {it['probabilidad_pct']}% | Conv.Hist: {conv_b}% | Rep: {rep_b}{conf_b}]</b>\n"
                f"   ⏱️ <b>{tiempo_b}</b> • <code>{uso_b}</code>\n"
                f"   💰 Inicio ({it['fecha_corta']}): <code>{formatear_precio(it['precio_inicio'])}</code> ➔ Actual: <code>{formatear_precio(it['precio_f'])}</code> (<b>{it['var_seq']:+.2f}%</b>)\n"
                f"   📐 <code>{it['estructura_1d']} | 1h: {it['var_1h']:+.2f}% | RSI: {it['rsi_1h']}</code>\n"
            )
            if mot:
                msg += f"   💡 <i>{mot}</i>\n"
            msg += f"   └ <a href=\"{html.escape(u_ia)}\">📊 Resumen IA</a> | <a href=\"{html.escape(u_tr)}\">🔶 Tradear</a>\n\n"
        else:
            msg += (
                f"• <b>{sim}</b> (Prob: <b>{it['probabilidad_pct']}%</b> | Conv.Hist: <b>{conv_b}%</b> | Rep: {rep_b}{conf_b}) | <b>{tiempo_b}</b>\n"
                f"  💰 Actual: <code>{formatear_precio(it['precio_f'])}</code> (<b>{it['cambio_f']:+.2f}%</b>) | <a href=\"{html.escape(u_ia)}\">📊 Resumen IA</a> | <a href=\"{html.escape(u_tr)}\">🔶 Tradear</a>\n\n"
            )

    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        if os.path.exists(fname):
            os.remove(fname)
        return

    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    texto_limpio = msg.strip()
    cabe = len(texto_limpio) <= 1020

    try:
        for _ in range(3):
            try:
                pf = {"chat_id": TELEGRAM_CHAT_ID}
                if tid:
                    pf["message_thread_id"] = tid
                if cabe:
                    pf.update({"caption": texto_limpio, "parse_mode": "HTML"})
                with open(fname, 'rb') as ph:
                    res = requests.post(url, data=pf, files={"photo": ph}, timeout=25).json()
                    if not res.get("ok") and "thread not found" in str(res.get("description", "")).lower():
                        pf.pop("message_thread_id", None)
                        ph.seek(0)
                        res = requests.post(url, data=pf, files={"photo": ph}, timeout=25).json()
                if res.get("ok"):
                    if not cabe:
                        enviar_texto_telegram(texto_limpio)
                    return
            except Exception as e:
                log.warning(f"Error bloque {num_bloque}: {e}")
            time.sleep(3)
    finally:
        if os.path.exists(fname):
            try:
                os.remove(fname)
            except Exception:
                pass


def enviar_resumen_ranking_ia(reporte_ia, dt_art):
    prio_list = reporte_ia.get("ranking_prioridad_etapa2", [])
    seg_list = reporte_ia.get("seguimiento_verde_amarillo", [])
    if not prio_list and not seg_list:
        return

    fecha_str = dt_art.strftime('%Y-%m-%d %H:%M ART')
    msg = (
        f"🧠 <b>ASISTENTE IA • RANKING DE PRIORIDAD & VENTANA TEMPORAL</b>\n"
        f"📅 <code>{fecha_str}</code>\n"
        f"<i>{html.escape(reporte_ia.get('diagnostico_global', ''))}</i>\n\n"
    )

    msg += "🏆 <b>1. RANKING PRIORIDAD ➔ PASAN A ETAPA 2 (PRE-EXPLOSIÓN):</b>\n"
    if prio_list:
        for idx, p in enumerate(prio_list, 1):
            msg += (
                f"{idx}. <b>{p['ticker']}</b> ({p['etapa_actual']} • Blindaje {p['blindaje_pct']}% | Conv.Hist {p['conv_historica_segmento_pct']}%)\n"
                f"   ⏱️ <b>{p['etiqueta_tiempo']}</b> | Stop: <code>{p['stop_sugerido_pct']}%</code>\n"
                f"   💡 <i>{html.escape(p['dictamen_ia'])}</i>\n"
            )
    else:
        msg += "⏳ <i>Ninguna moneda completó hoy todos los requisitos para ingresar al Ranking de Prioridad Etapa 2.</i>\n"

    msg += "\n📋 <b>2. EN SEGUIMIENTO VERDE / AMARILLO (PROGRAMACIÓN SEMANAL ETAPA 1):</b>\n"
    if seg_list:
        for s_it in seg_list[:6]:
            msg += (
                f"• <b>{s_it['ticker']}</b> ({s_it['etapa_actual']} • Rep {s_it['recurrencia']}) — "
                f"<b>{s_it['etiqueta_tiempo']}</b> (<code>{s_it['uso_operativo']}</code>)\n"
            )
    else:
        msg += "<i>Sin monedas activas en seguimiento semanal.</i>\n"

    enviar_texto_telegram(msg)


# ==============================================================================
# 8. EJECUCIÓN EN CADENA
# ==============================================================================
def paso_1_cargar_estado_y_confluencia(ctx: dict) -> dict:
    log.info("[PASO 1/7] Cargando historial y mapa de confluencia Pre-Explosión...")
    ctx["hist"] = cargar_historial()
    ctx["mapa_pre"] = cargar_mapa_pre_explosion()
    return ctx


def paso_2_obtener_mercado_binance(ctx: dict) -> dict:
    log.info("[PASO 2/7] Consultando mercado Spot y pares activos en Binance...")
    ctx["session"] = crear_sesion_binance()
    activos, datos = obtener_datos_binance(ctx["session"])
    ctx["activos"] = activos
    ctx["datos"] = datos
    ctx["mercado_ok"] = bool(datos and activos)
    return ctx


def paso_3_ejecutar_posta_colores(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 3/7] Ejecutando posta de colores (Verde -> Amarillo Filtro Hist -> Rojo)...")
    grupos, hist, dictamen, alertas, mapa_mkt = ejecutar_posta_colores(
        ctx["session"], ctx["datos"], ctx["activos"], ctx["hist"], ctx["mapa_pre"]
    )
    ctx["grupos"] = grupos
    ctx["hist"] = hist
    ctx["dictamen"] = dictamen
    ctx["alertas"] = alertas
    ctx["mapa_mkt"] = mapa_mkt
    return ctx


def paso_4_consolidar_historial_klines(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 4/7] Consolidando historial completo y backfilling de klines...")
    ctx["hist_comp"] = actualizar_historial_completo_tactico(
        ctx["session"], ctx["hist"], ctx["mapa_mkt"], ctx["mapa_pre"], ctx["grupos"]
    )
    return ctx


def paso_5_asistente_ia_y_prioridad(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 5/7] Ejecutando Asistente IA y ranking de prioridad hacia Etapa 2...")
    ctx["reporte_ia"] = ejecutar_asistente_ia_tactico(
        ctx["hist_comp"], ctx["grupos"], ctx["hist"], ctx["mapa_pre"]
    )
    return ctx


def paso_6_generar_excel_tactico(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 6/7] Generando y recalculando Excel táctico de 6 hojas...")
    ctx["excel_path"] = generar_excel_tactico(ctx["hist_comp"], ctx["reporte_ia"])
    return ctx


def paso_7_notificar_telegram_y_excel(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        log.error("ERROR: Sin datos de Binance.")
        return ctx

    log.info("[PASO 7/7] Enviando alertas, bloques y reporte IA a Telegram...")
    dt_art = ctx["dt_art"]
    grupos = ctx["grupos"]
    reporte_ia = ctx["reporte_ia"]
    hist = ctx["hist"]

    for al in ctx.get("alertas", []):
        enviar_alerta_posta(al, dt_art)
        time.sleep(1.5)

    enviar_bloque_posta(1, "🔴 <b>1. ROJO • CONFIRMACIÓN REAL DE SUBIDA / COMPRIMIDAS (⭐⭐⭐)</b>", grupos["ROJO"], "Ninguna moneda completó aún la confirmación Verde -> Amarillo -> Rojo.", dt_art, ctx.get("dictamen", ""))
    time.sleep(2)
    enviar_bloque_posta(2, "🟡 <b>2. AMARILLO • FILTRO PROFUNDO DE HISTORIAL OK (⭐⭐)</b>", grupos["AMARILLO"], "Ninguna moneda en Verde superó aún el filtro profundo de historial hacia Amarillo.", dt_art)
    time.sleep(2)
    enviar_bloque_posta(3, "🟢 <b>3. VERDE • HALLAZGOS LIMPIOS PARA PROGRAMACIÓN SEMANAL (⭐)</b>", grupos["VERDE"], "Sin monedas ocultas limpias en Verde en este ciclo.", dt_art)
    time.sleep(2)
    enviar_resumen_ranking_ia(reporte_ia, dt_art)

    hoy_str = dt_art.strftime('%Y-%m-%d')
    es_manual = (os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch")
    es_cierre = (dt_art.hour == 23 and dt_art.minute >= 30 and hist.get("ultimo_envio_excel") != hoy_str)
    if es_cierre or es_manual:
        time.sleep(1.5)
        cap_xls = (
            f"📊 <b>Excel Histórico Cazador Táctico + Similitud Temporal ({hoy_str}):</b> "
            f"{reporte_ia['total_senales_historicas']} señales auditadas | "
            f"Prioridad Etapa 2: {len(reporte_ia.get('ranking_prioridad_etapa2', []))} monedas | "
            f"Stop óptimo: <code>{reporte_ia['stop_optimo_sugerido_pct']}%</code>."
        )
        if enviar_telegram_documento(ctx.get("excel_path", EXCEL_TACTICO_FILE), cap_xls) and not es_manual:
            hist["ultimo_envio_excel"] = hoy_str
            guardar_historial(hist)
    return ctx


def ejecutar_cadena(pipeline: list, dt_art: datetime):
    estado = {"dt_art": dt_art}
    for paso in pipeline:
        estado = paso(estado)
        if not estado.get("mercado_ok", True):
            break
    return estado


def main():
    dt_art = ahora_art()
    log.info(f"Iniciando cadena ETAPA 1 • CAZADOR TÁCTICO ({dt_art.strftime('%H:%M:%S')} ART)...")
    pipeline = [
        paso_1_cargar_estado_y_confluencia,
        paso_2_obtener_mercado_binance,
        paso_3_ejecutar_posta_colores,
        paso_4_consolidar_historial_klines,
        paso_5_asistente_ia_y_prioridad,
        paso_6_generar_excel_tactico,
        paso_7_notificar_telegram_y_excel,
    ]
    ejecutar_cadena(pipeline, dt_art)
    log.info("Cadena Cazador Táctico finalizada.")


if __name__ == "__main__":
    main()
