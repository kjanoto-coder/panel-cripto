#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT MATRIZ CENTRAL V6.3 • ÚNICA FUENTE DE VERDAD + CAPA ASISTENTE & JEFE
- Espejo en vivo, atómico y sincronizado para Asistente/Jefe y Trader IA.
- Asistente + Jefe toman información limpia de Matriz Central + corroboración con Excel Pre-Explosión,
  aplican las 4 normativas, calculan zonas de entrada/SL/TP1/TP2 consistentes y mantienen >= 3 relevos listos
  para que el Trader nunca quede parado al cerrar/rotar una operación.
"""

import os
import re
import sys
import json
import glob
import html
import time
import uuid
import hashlib
import threading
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

SCHEMA_VERSION = "6.3.0"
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

# Salidas maestras, memoria persistente y pase servido Asistente+Jefe -> Trader
EXCEL_MATRIZ_MAESTRA = "MATRIZ_CENTRAL_MAESTRA.xlsx"
JSON_CEREBRO_CENTRAL = "cerebro_matriz_central.json"
JSON_ESTADO_CENTRAL = "estado_matriz_central.json"
JSON_POOL_VERDE = "historial_pool_verde.json"
JSON_PASE_TRADER = (
    os.getenv("JSON_PASE_TRADER", "pase_trader_ia.json").strip() or "pase_trader_ia.json"
)
JSON_REPORTE_VIVO_MATRIZ = (
    os.getenv("JSON_REPORTE_VIVO_MATRIZ", "reporte_vivo_matriz_central.json").strip()
    or "reporte_vivo_matriz_central.json"
)

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]
PESO_FASE = {"ROJO": 3, "AMARILLO": 2, "VERDE": 1}
UMBRAL_BB_COMPRIMIDA_PCT = 6.5
MAX_ORDENES_P2 = 4
MIN_VOL_GANADORAS_USDT = 100_000.0
MIN_PCT_GANADORAS = 8.0
MIN_RELEVOS_LISTOS = 3
MAX_VAR_24H_TECHO_SIN_RETROCESO = 18.0

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX",
}

_MATRIZ_LOCK = threading.Lock()
_ULTIMA_DECISION_VIVA = {"decision": None, "ruta_excel": None, "inicio": None, "pase_trader": None}


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def ahora_utc() -> datetime:
    return datetime.now(timezone.utc)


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
        return float(default)
    if isinstance(val, (int, float)):
        f = float(val)
        return f if f == f and abs(f) != float("inf") else float(default)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if m:
        try:
            f = float(m.group(0))
            return f if f == f and abs(f) != float("inf") else float(default)
        except Exception:
            return float(default)
    return float(default)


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


def parsear_alineacion_5m(alin_str: str) -> tuple:
    m = re.search(r"(\d+)\s*/\s*(\d+)", str(alin_str or ""))
    if not m:
        return 0, 4
    try:
        return int(m.group(1)), max(1, int(m.group(2)))
    except Exception:
        return 0, 4


def obtener_campo(row: dict, *claves, default=None):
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
    base_sin_ext, ext = os.path.splitext(nombre)
    if ext:
        alt = glob.glob(f"**/{base_sin_ext}*{ext}", recursive=True)
        if alt:
            alt.sort(key=lambda p: -os.path.getmtime(p))
            return alt[0]
    return ""


def cargar_json(nombre: str, errores: list = None) -> dict:
    ruta = buscar_archivo(nombre)
    if not ruta:
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception as e:
        if errores is not None:
            errores.append(f"JSON corrupto o ilegible ({nombre}): {e}")
        return {}


def escribir_json_atomico(ruta: str, payload: dict, errores: list = None) -> bool:
    tmp_path = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:8]}.tmp"
    try:
        carpeta = os.path.dirname(os.path.abspath(ruta))
        if carpeta and not os.path.exists(carpeta):
            os.makedirs(carpeta, exist_ok=True)
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_path, ruta)
        return True
    except Exception as e:
        if errores is not None:
            errores.append(f"Error escritura atómica JSON ({ruta}): {e}")
        try:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        except Exception:
            pass
        return False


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


def _request_json_con_reintento(session: requests.Session, urls: list, timeout: int = 12, label: str = "API"):
    ultimo_err = ""
    for url in urls:
        for intento in range(3):
            try:
                r = session.get(url, timeout=timeout)
                if r.status_code == 200:
                    data = r.json()
                    if data is not None:
                        return data, ""
                    ultimo_err = f"{label} {url} -> JSON vacío/null"
                else:
                    ultimo_err = f"{label} {url} -> HTTP {r.status_code}"
            except Exception as e:
                ultimo_err = f"{label} {url} -> {e}"
            if intento < 2:
                time.sleep(0.5 * (intento + 1))
    return None, ultimo_err


def obtener_mercado_vivo() -> dict:
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0 (MatrizCentral/6.3)", "Accept": "application/json"})

    errores_red = []
    activos = set()
    ex_data, err_ex = _request_json_con_reintento(
        session,
        [
            "https://api.binance.com/api/v3/exchangeInfo",
            "https://data-api.binance.vision/api/v3/exchangeInfo",
        ],
        timeout=12,
        label="exchangeInfo",
    )
    if isinstance(ex_data, dict):
        activos = {
            s["symbol"]
            for s in ex_data.get("symbols", [])
            if isinstance(s, dict) and s.get("status") == "TRADING" and s.get("quoteAsset") == "USDT"
        }
    elif err_ex:
        errores_red.append(err_ex)

    tickers_data, err_tk = _request_json_con_reintento(
        session,
        [
            "https://api.binance.com/api/v3/ticker/24hr",
            "https://data-api.binance.vision/api/v3/ticker/24hr",
        ],
        timeout=15,
        label="ticker/24hr",
    )
    if not isinstance(tickers_data, list):
        tickers_data = []
        if err_tk:
            errores_red.append(err_tk)

    mapa_vivo = {}
    ganadoras_hoy = []
    ts_live_utc = ahora_utc().isoformat()

    for t in tickers_data:
        if not isinstance(t, dict):
            continue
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
            if precio <= 0 or precio != precio:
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
                "fuente_precio": "BINANCE_LIVE",
                "mercado_vivo_ok": True,
                "ts_live_utc": ts_live_utc,
            }
            mapa_vivo[tk] = info
            if pct >= MIN_PCT_GANADORAS and vol >= MIN_VOL_GANADORAS_USDT:
                ganadoras_hoy.append(info)
        except Exception:
            continue

    ganadoras_hoy.sort(key=lambda x: (-x["cambio_24h"], -x["vol_usdt"]))
    mercado_ok = len(mapa_vivo) > 0

    return {
        "mapa_vivo": mapa_vivo,
        "ganadoras_hoy": ganadoras_hoy[:15],
        "mercado_vivo_ok": mercado_ok,
        "pares_activos_count": len(mapa_vivo),
        "errores_red": errores_red,
        "ts_live_utc": ts_live_utc,
    }


def resolver_precio_activo(tk: str, mapa_vivo: dict, *candidatos_respaldo) -> tuple:
    vivo = mapa_vivo.get(tk)
    if vivo and a_float(vivo.get("precio"), 0.0) > 0:
        return float(vivo["precio"]), "BINANCE_LIVE", True
    for origen, val in candidatos_respaldo:
        p = a_float(val, 0.0)
        if p > 0:
            return p, f"RESPALDO_{origen}", False
    return 0.0, "SIN_PRECIO", False


def cargar_etapa_1(errores: list) -> dict:
    ruta_xl = buscar_archivo(EXCEL_ETAPA_1)
    wb = None
    if ruta_xl:
        try:
            wb = openpyxl.load_workbook(ruta_xl, data_only=True)
        except Exception as e:
            errores.append(f"Error abriendo Excel Etapa 1 ({ruta_xl}): {e}")

    radar_activo = leer_hoja_excel(wb, "2_RADAR_ACTIVO_IA")
    registro_maestro = leer_hoja_excel(wb, "3_REGISTRO_MAESTRO")
    rep_ia = cargar_json(JSON_ETAPA_1_IA, errores)
    perlas = cargar_json(JSON_ETAPA_1_PERLAS, errores)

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

    return {"ok": bool(monedas_e1), "monedas": monedas_e1, "fuente_excel": os.path.basename(ruta_xl) if ruta_xl else ""}


def cargar_etapa_2(errores: list) -> dict:
    ruta_xl = buscar_archivo(EXCEL_ETAPA_2_V3) or buscar_archivo(EXCEL_ETAPA_2_ALT)
    wb = None
    if ruta_xl:
        try:
            wb = openpyxl.load_workbook(ruta_xl, data_only=True)
        except Exception as e:
            errores.append(f"Error abriendo Excel Etapa 2 ({ruta_xl}): {e}")

    hoja_contrato = leer_hoja_excel(wb, "0_TOP_OPERATIVO_MATRIZ")
    hoja_resumen = leer_hoja_excel(wb, "8_RESUMEN_VER_AMA_ROJ") or leer_hoja_excel(wb, "7_RESUMEN_VER_AMA_ROJ")
    hoja_5m = leer_hoja_excel(wb, "17_PREGATILLO_5M_FUTURO") or leer_hoja_excel(wb, "17_PRE_GATILLO_5M_ROJAS")
    hoja_cand = leer_hoja_excel(wb, "2_CANDIDATAS_PRE_EXPLOSION")
    hoja_patrones_roj = leer_hoja_excel(wb, "16_PATRONES_GANADORAS_VS_ROJAS")
    rep_e2 = cargar_json(JSON_ETAPA_2_IA, errores)

    recurrencia_roja = {}
    for row in hoja_patrones_roj:
        tk = normalizar_ticker(obtener_campo(row, "Moneda", "Ticker"))
        if not tk:
            continue
        veces = int(a_float(obtener_campo(row, "Veces_Rojo", "Recurrencia_Rojo", "Veces ROJO", "Veces"), 0))
        if veces > 0:
            recurrencia_roja[tk] = max(recurrencia_roja.get(tk, 0), veces)

    mapa_5m = {}
    for row in hoja_5m:
        tk = normalizar_ticker(obtener_campo(row, "Moneda", "Ticker"))
        if not tk:
            continue
        bb_raw = obtener_campo(row, "BB 1H", "BB_Width_1H", "BB Width 1h", "Compresión BB", default="-")
        bb_str = str(bb_raw).strip()
        if re.match(r"^\d+(?:\.\d+)?$", bb_str):
            bb_val = float(bb_str)
            bb_str = (
                f"Comprimida ({bb_val:.2f}%)"
                if bb_val <= UMBRAL_BB_COMPRIMIDA_PCT
                else f"Ancho ({bb_val:.2f}%)"
            )
        vol_5m = a_float(obtener_campo(row, "Vol 5m", "Vol_5m", "Vol Surge 5m", "Vol_Surge_5m"), 0.0)
        taker_buy = a_float(obtener_campo(row, "Taker Buy", "Taker_Buy_Ratio", "Taker Buy %"), 0.0)
        mapa_5m[tk] = {
            "alineacion_5m": str(obtener_campo(row, "Alineación 5m", "Alineacion_5m", "Score 5m", default="0/4")).strip(),
            "bb_1h": bb_str,
            "estado_5m": str(obtener_campo(row, "Estado Gatillo", "Acción", "Falta_Para_Disparo_5m", default="")).strip(),
            "vol_5m_mult": vol_5m,
            "taker_buy_pct": taker_buy,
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
            "vol_5m_mult": info_5m.get("vol_5m_mult", 0.0),
            "taker_buy_pct": info_5m.get("taker_buy_pct", 0.0),
        }

    top_10_e2 = []
    if isinstance(rep_e2, dict) and rep_e2.get("top_10_potencial"):
        for it in rep_e2.get("top_10_potencial") or []:
            if not isinstance(it, dict):
                continue
            tk = normalizar_ticker(it.get("ticker") or it.get("symbol"))
            if not tk:
                continue
            info_5m = mapa_5m.get(tk, {})
            prev = mapa_e2_detalle.get(tk, {})
            col_raw = str(it.get("color_actual") or prev.get("color") or "ROJO").upper()
            col_norm = "ROJO" if "ROJ" in col_raw else ("AMARILLO" if "AMARILL" in col_raw else "VERDE")
            reg = {
                "ticker": tk,
                "rank_top10": int(a_float(it.get("rank_top10"), len(top_10_e2) + 1)),
                "rank_top5": int(a_float(it.get("rank_top5"), 0)),
                "color": col_norm,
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
                "vol_5m_mult": a_float(it.get("vol_5m_mult"), info_5m.get("vol_5m_mult", prev.get("vol_5m_mult", 0.0))),
                "taker_buy_pct": a_float(it.get("taker_buy_pct"), info_5m.get("taker_buy_pct", prev.get("taker_buy_pct", 0.0))),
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
                "vol_5m_mult": info_5m.get("vol_5m_mult", prev.get("vol_5m_mult", 0.0)),
                "taker_buy_pct": info_5m.get("taker_buy_pct", prev.get("taker_buy_pct", 0.0)),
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

    caida_set = set()
    for x in rep_e2.get("perdedoras_caida_libre") or []:
        tk_c = normalizar_ticker(x.get("ticker") if isinstance(x, dict) else x)
        if tk_c:
            caida_set.add(tk_c)

    return {
        "ok": bool(top_10_e2 or amarillas or rojas),
        "top_10_e2": top_10_e2[:10],
        "amarillas": amarillas,
        "rojas": rojas,
        "mapa_5m": mapa_5m,
        "mapa_e2_detalle": mapa_e2_detalle,
        "recurrencia_roja": recurrencia_roja,
        "caida_libre": caida_set,
        "fuente_excel": os.path.basename(ruta_xl) if ruta_xl else "",
    }


def cargar_etapa_3(errores: list) -> dict:
    rep_g = cargar_json(JSON_ETAPA_3_IA, errores)
    bonus_map = {}
    for it in rep_g.get("ranking_asistente_ia") or []:
        if not isinstance(it, dict):
            continue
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


def cargar_en_custodia(errores: list) -> set:
    en_custodia = set()
    est_g = cargar_json(JSON_GESTOR_ESTADO, errores)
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
                    if any(k in est for k in ("ABIERTA", "CUSTODIA", "ACTIVA")):
                        tk = normalizar_ticker(obtener_campo(r, "Moneda", "Ticker"))
                        if tk:
                            en_custodia.add(tk)
        except Exception as e:
            errores.append(f"Error leyendo custodia Excel ({ruta_xl}): {e}")
    return en_custodia


def actualizar_pool_verde_persistente(
    etapa1_top10: list,
    etapa1_top5_set: set,
    e2_rojas_set: set,
    e2_amarillas_set: set,
    mapa_vivo: dict,
    fecha_hoy: str,
    errores: list,
) -> list:
    pool_data = cargar_json(JSON_POOL_VERDE, errores)
    items = pool_data.get("monedas") if isinstance(pool_data.get("monedas"), dict) else {}

    for m in etapa1_top10:
        tk = m.get("ticker", "")
        if not tk or not es_ticker_valido(tk):
            continue
        p_act, fuente_p, en_vivo = resolver_precio_activo(
            tk,
            mapa_vivo,
            ("E1_ACT", m.get("precio_actual")),
            ("E1_INI", m.get("precio_inicio")),
        )
        blind_val = a_float(m.get("blindaje_pct"), 75.0)
        ventana_val = m.get("ventana_dias") or m.get("ventana") or "2-5 días"
        est_1d = m.get("estructura_1d") or "Suelo / Base 1d"

        if tk not in items or not isinstance(items[tk], dict):
            items[tk] = {
                "ticker": tk,
                "fecha_ingreso": fecha_hoy,
                "precio_ingreso": p_act,
                "precio_actual": p_act,
                "var_desde_ingreso_pct": 0.0,
                "elegida_top5_e1": tk in etapa1_top5_set,
                "fase_actual": "VERDE",
                "estado_pool": "ACTIVO_VERDE",
                "blindaje_e1": blind_val,
                "estructura_1d": est_1d,
                "ventana_dias": ventana_val,
                "dias_seguimiento": 0,
                "fuente_precio": fuente_p,
                "mercado_vivo_ok": en_vivo,
            }
        else:
            if tk in etapa1_top5_set:
                items[tk]["elegida_top5_e1"] = True
            items[tk]["blindaje_e1"] = max(a_float(items[tk].get("blindaje_e1"), 0.0), blind_val)
            if not items[tk].get("precio_ingreso") and p_act > 0:
                items[tk]["precio_ingreso"] = p_act

    pool_verde_puro = []
    for tk, info in list(items.items()):
        if not es_ticker_valido(tk) or not isinstance(info, dict):
            items.pop(tk, None)
            continue

        p_act, fuente_p, en_vivo = resolver_precio_activo(
            tk,
            mapa_vivo,
            ("POOL_PREV", info.get("precio_actual")),
            ("POOL_ING", info.get("precio_ingreso")),
        )
        p_ing = a_float(info.get("precio_ingreso") or p_act, 0.0)
        var_ing = round(((p_act - p_ing) / p_ing) * 100.0, 2) if p_ing > 0 and p_act > 0 else 0.0

        try:
            d0 = datetime.strptime(str(info.get("fecha_ingreso") or fecha_hoy)[:10], "%Y-%m-%d")
            d1 = datetime.strptime(fecha_hoy, "%Y-%m-%d")
            dias = max(0, (d1 - d0).days)
        except Exception:
            dias = 0

        fase = "ROJO" if tk in e2_rojas_set else ("AMARILLO" if tk in e2_amarillas_set else "VERDE")

        if var_ing >= 15.0 or (var_ing <= -8.0 and dias >= 3):
            items.pop(tk, None)
            continue

        vivo = mapa_vivo.get(tk, {})
        info["precio_actual"] = p_act
        info["var_desde_ingreso_pct"] = var_ing
        info["fase_actual"] = fase
        info["estado_pool"] = (
            "ACTIVO_VERDE"
            if fase == "VERDE"
            else ("PROMOCIONADO_ROJO" if fase == "ROJO" else "PROMOCIONADO_AMARILLO")
        )
        info["dias_seguimiento"] = dias
        info["var_24h"] = a_float(vivo.get("cambio_24h"), 0.0)
        info["vol_usdt"] = a_float(vivo.get("vol_usdt"), 0.0)
        info["fuente_precio"] = fuente_p
        info["mercado_vivo_ok"] = en_vivo

        if fase == "VERDE":
            pool_verde_puro.append(info)

    pool_verde_puro.sort(
        key=lambda x: (
            not x.get("elegida_top5_e1", False),
            -a_float(x.get("blindaje_e1"), 0.0),
            -a_float(x.get("vol_usdt"), 0.0),
        )
    )

    escribir_json_atomico(
        JSON_POOL_VERDE,
        {
            "schema_version": SCHEMA_VERSION,
            "actualizado": fecha_hoy,
            "pool_verde_count": len(pool_verde_puro),
            "monedas": items,
        },
        errores,
    )

    return pool_verde_puro


def construir_orden_unificada(
    *,
    orden_id: str,
    carril: str,
    ticker: str,
    estado_orden: str,
    accion: str,
    prioridad: str,
    modo_entrada: str,
    horizonte: str,
    precio_entrada: float,
    limit_1: float,
    limit_2: float,
    stop_loss: float,
    tp1: float,
    tp2: float,
    var_24h: float,
    vol_usdt: float,
    score: float,
    blindaje_e1: float,
    bonus_e3: int,
    alineacion_5m: str,
    bb_1h: str,
    bb_confirmada_comp: bool,
    en_custodia: bool,
    fuente_precio: str,
    mercado_vivo_ok: bool,
    motivo: str,
    ts_art: str,
    ts_utc: str,
) -> dict:
    p = round(float(precio_entrada), 8) if precio_entrada > 0 else 0.0
    return {
        "orden_id": orden_id,
        "carril": carril,
        "ticker": ticker,
        "symbol": f"{ticker}USDT",
        "estado_orden": estado_orden,
        "accion": accion,
        "prioridad": prioridad,
        "modo_entrada": modo_entrada,
        "horizonte": horizonte,
        "precio_referencia": p,
        "precio_entrada": p,
        "limit_1": round(float(limit_1), 8) if limit_1 > 0 else p,
        "limit_2": round(float(limit_2), 8) if limit_2 > 0 else p,
        "limit_escalonada": round(float(limit_1), 8) if limit_1 > 0 else p,
        "stop_loss": round(float(stop_loss), 8) if stop_loss > 0 else 0.0,
        "tp1": round(float(tp1), 8) if tp1 > 0 else 0.0,
        "tp2": round(float(tp2), 8) if tp2 > 0 else 0.0,
        "var_24h": round(float(var_24h), 2),
        "vol_usdt": round(float(vol_usdt), 2),
        "score": round(float(score), 1),
        "score_final": round(float(score), 1),
        "blindaje_e1": round(float(blindaje_e1), 1),
        "bonus_e3": int(bonus_e3),
        "alineacion_5m": str(alineacion_5m or "0/4"),
        "bb_1h": str(bb_1h or "-"),
        "bb_confirmada_comp": bool(bb_confirmada_comp),
        "en_custodia": bool(en_custodia),
        "fuente_precio": fuente_precio,
        "mercado_vivo_ok": bool(mercado_vivo_ok),
        "motivo": motivo,
        "timestamp_art": ts_art,
        "timestamp_utc": ts_utc,
    }


def firma_ordenes_canonica(ordenes: list) -> str:
    base = [
        {
            "ticker": o.get("ticker"),
            "carril": o.get("carril"),
            "estado_orden": o.get("estado_orden"),
            "prioridad": o.get("prioridad"),
            "accion": o.get("accion"),
            "modo_entrada": o.get("modo_entrada"),
            "precio_entrada": round(a_float(o.get("precio_entrada"), 0.0), 8),
            "limit_1": round(a_float(o.get("limit_1"), 0.0), 8),
            "limit_2": round(a_float(o.get("limit_2"), 0.0), 8),
            "stop_loss": round(a_float(o.get("stop_loss"), 0.0), 8),
            "tp1": round(a_float(o.get("tp1"), 0.0), 8),
            "tp2": round(a_float(o.get("tp2"), 0.0), 8),
            "en_custodia": bool(o.get("en_custodia")),
        }
        for o in (ordenes or [])
    ]
    raw = json.dumps(base, ensure_ascii=False, sort_keys=True)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:16]


def construir_matriz_5_etapas(
    e1: dict, e2: dict, e3: dict, en_custodia: set, mercado_info: dict, run_id: str, errores: list
) -> dict:
    ahora_dt = ahora_art()
    ahora_u = ahora_utc()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    ts_utc = ahora_u.strftime("%Y-%m-%dT%H:%M:%SZ")
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")

    mapa_vivo = mercado_info.get("mapa_vivo") or {}
    ganadoras_hoy = mercado_info.get("ganadoras_hoy") or []
    mercado_vivo_global_ok = bool(mercado_info.get("mercado_vivo_ok"))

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
            -a_float(x.get("blindaje_pct"), 0.0),
            -_peso_e2(x["ticker"]),
            -a_float(mapa_vivo.get(x["ticker"], {}).get("vol_usdt"), 0.0),
            not x.get("en_radar_activo", False),
        )
    )

    etapa1_top10 = []
    for idx, m in enumerate(candidatas_e1[:10], 1):
        tk = m["ticker"]
        vivo = mapa_vivo.get(tk, {})
        p_act, fuente_p, en_vivo = resolver_precio_activo(
            tk, mapa_vivo, ("E1_INI", m.get("precio_inicio"))
        )
        pasa_e2 = idx <= 5
        ventana_e1 = m.get("ventana") or "2-5 días"
        etapa1_top10.append({
            "rank": idx,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "elegida_top5": pasa_e2,
            "etiqueta": "⭐ TOP 5 -> PASA A E2" if pasa_e2 else "🟢 FILTRADA E1",
            "blindaje_pct": a_float(m.get("blindaje_pct"), 75.0),
            "precio_actual": p_act,
            "var_24h": a_float(vivo.get("cambio_24h"), 0.0),
            "vol_usdt": a_float(vivo.get("vol_usdt"), 0.0),
            "estructura_1d": m.get("estructura_1d") or "Suelo / Base 1d",
            "ventana": ventana_e1,
            "ventana_dias": ventana_e1,
            "en_custodia": tk in en_custodia,
            "fuente_precio": fuente_p,
            "mercado_vivo_ok": en_vivo,
        })

    etapa1_top5_set = {x["ticker"] for x in etapa1_top10 if x["elegida_top5"]}

    pool_verde_puro = actualizar_pool_verde_persistente(
        etapa1_top10, etapa1_top5_set, e2_rojas_set, e2_amarillas_set, mapa_vivo, fecha_hoy, errores
    )

    amarillas_detalle = []
    vistos_ama = set()
    for a in e2.get("amarillas", []):
        tk = a["ticker"]
        if not es_ticker_valido(tk) or tk in vistos_ama:
            continue
        vistos_ama.add(tk)
        vivo = mapa_vivo.get(tk, {})
        p_act, fuente_p, en_vivo = resolver_precio_activo(tk, mapa_vivo, ("E2_AMA", a.get("precio")))
        amarillas_detalle.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "precio_actual": p_act,
            "var_24h": a_float(vivo.get("cambio_24h"), 0.0),
            "score": int(a_float(a.get("score"), 75)),
            "ruta": a.get("ruta", "🟢→🟡"),
            "elegida_top5_e1": tk in etapa1_top5_set,
            "fuente_precio": fuente_p,
            "mercado_vivo_ok": en_vivo,
        })
    amarillas_detalle.sort(key=lambda x: -a_float(x.get("score"), 0.0))

    rojas_detalle = []
    vistos_roj = set()
    for r in e2.get("rojas", []):
        tk = r["ticker"]
        if not es_ticker_valido(tk) or tk in vistos_roj:
            continue
        vistos_roj.add(tk)
        vivo = mapa_vivo.get(tk, {})
        p_act, fuente_p, en_vivo = resolver_precio_activo(tk, mapa_vivo, ("E2_ROJ", r.get("precio")))
        rojas_detalle.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "precio_actual": p_act,
            "score": int(a_float(r.get("score"), 85)),
            "ruta": r.get("ruta", "🟢→🟡→🔴"),
            "var_24h": a_float(vivo.get("cambio_24h"), 0.0),
            "elegida_top5_e1": tk in etapa1_top5_set,
            "fuente_precio": fuente_p,
            "mercado_vivo_ok": en_vivo,
        })
    rojas_detalle.sort(key=lambda x: -a_float(x.get("score"), 0.0))

    candidatas_verdes_dias = [
        p
        for p in pool_verde_puro
        if p.get("fase_actual") == "VERDE"
        and p["ticker"] not in en_custodia
        and a_float(p.get("precio_actual"), 0.0) > 0
        and a_float(p.get("var_24h"), 0.0) <= 6.0
    ]
    candidatas_verdes_dias.sort(
        key=lambda x: (
            not x.get("elegida_top5_e1", False),
            -a_float(x.get("blindaje_e1"), 0.0),
            -a_float(x.get("vol_usdt"), 0.0),
        )
    )

    ordenes_trader_verdes = []
    for idx, v in enumerate(candidatas_verdes_dias[:3], 1):
        tk = v["ticker"]
        p_ent, fuente_p, en_vivo = resolver_precio_activo(
            tk, mapa_vivo, ("POOL_ACT", v.get("precio_actual")), ("POOL_ING", v.get("precio_ingreso"))
        )
        if p_ent <= 0:
            continue
        b3 = bonus_e3.get(tk, {})
        horiz = v.get("ventana_dias") or "2-5 días"
        lim1 = round(p_ent * 0.985, 8)
        lim2 = round(p_ent * 0.970, 8)
        sl = round(p_ent * 0.958, 8)
        tp1 = round(p_ent * 1.12, 8)
        tp2 = round(p_ent * 1.20, 8)
        motivo_txt = (
            f"Verde madurando ({int(a_float(v.get('dias_seguimiento'), 0))}d en radar) • "
            f"{v.get('estructura_1d', 'Base 1d')} • Horizonte {horiz}"
        )
        ordenes_trader_verdes.append(
            construir_orden_unificada(
                orden_id=f"TRV-{fecha_hoy.replace('-', '')}-{idx:02d}",
                carril="TRADER_VERDE_DIAS",
                ticker=tk,
                estado_orden="LISTA_VERDE",
                accion="COMPRA_SOPORTE_DIAS",
                prioridad="VERDE • SOPORTE DÍAS",
                modo_entrada="LIMIT ESCALONADA (-1.5% / -3.0%)",
                horizonte=horiz,
                precio_entrada=p_ent,
                limit_1=lim1,
                limit_2=lim2,
                stop_loss=sl,
                tp1=tp1,
                tp2=tp2,
                var_24h=a_float(v.get("var_24h"), 0.0),
                vol_usdt=a_float(v.get("vol_usdt"), 0.0),
                score=a_float(v.get("blindaje_e1"), 75.0) + a_float(b3.get("bonus_matriz"), 0.0) * 0.15,
                blindaje_e1=a_float(v.get("blindaje_e1"), 75.0),
                bonus_e3=int(a_float(b3.get("bonus_matriz"), 0)),
                alineacion_5m=str((mapa_5m.get(tk) or {}).get("alineacion_5m") or "0/4"),
                bb_1h=str((mapa_5m.get(tk) or {}).get("bb_1h") or "Base 1H"),
                bb_confirmada_comp=False,
                en_custodia=False,
                fuente_precio=fuente_p,
                mercado_vivo_ok=en_vivo,
                motivo=motivo_txt,
                ts_art=ts_art,
                ts_utc=ts_utc,
            )
        )

    tickers_verdes_asignados = {o["ticker"] for o in ordenes_trader_verdes}

    pool_10_embudo = []
    vistos_pg = set()

    for lista_fuente in (
        [x["ticker"] for x in rojas_detalle],
        [x["ticker"] for x in amarillas_detalle],
        [x["ticker"] for x in etapa1_top10],
        [x["ticker"] for x in pool_verde_puro],
    ):
        for tk in lista_fuente:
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

        p_ent, fuente_p, en_vivo = resolver_precio_activo(
            tk,
            mapa_vivo,
            ("E2_DET", det_e2.get("precio_entrada")),
            ("E1_ACT", det_e1.get("precio_actual")),
        )
        var_24h = a_float(vivo.get("cambio_24h"), 0.0)
        vol_usdt = a_float(vivo.get("vol_usdt"), 0.0)

        fase_actual = "ROJO" if tk in e2_rojas_set else ("AMARILLO" if tk in e2_amarillas_set else "VERDE")
        ruta_col = det_e2.get("ruta_colores") or (
            "🟢→🟡→🔴" if fase_actual == "ROJO" else ("🟢→🟡" if fase_actual == "AMARILLO" else "🟢")
        )

        base_e2 = a_float(det_e2.get("potencial_99"), 0.0)
        blind_e1 = a_float(det_e1.get("blindaje_pct"), 80.0)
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
        score_total = round(min(99.9, max(0.0, score_raw + a_float(b3.get("bonus_matriz"), 0.0) * 0.15 + ajuste_bb)), 1)
        ya_en_cartera = tk in en_custodia

        evaluadas_pregatillo.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "color": fase_actual,
            "ruta_colores": ruta_col,
            "score_final": score_total,
            "blindaje_e1": blind_e1,
            "bonus_e3": int(a_float(b3.get("bonus_matriz"), 0)),
            "alineacion_5m": alin_5m,
            "bb_1h": bb_1h,
            "bb_confirmada_comp": bb_confirmada_comp,
            "bb_comprimida_ok": bb_comprimida_ok,
            "precio_entrada": p_ent,
            "fuente_precio": fuente_p,
            "mercado_vivo_ok": en_vivo,
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "en_custodia": ya_en_cartera,
            "elegida_top5": tk in etapa1_top5_set,
        })

    evaluadas_pregatillo.sort(
        key=lambda x: (
            not x.get("bb_comprimida_ok", True),
            -a_float(x["score_final"], 0.0),
            -PESO_FASE.get(str(x.get("color", "")).upper(), 1),
            -a_float(x["vol_usdt"], 0.0),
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
            estado_orden = "BLOQUEADA_CUSTODIA"
            accion = "MANTENER_CUSTODIA"
            limit1 = p_ent
            limit2 = p_ent
        elif es_rojo and gatillo_5m_ok and bb_ok and idx <= 5 and p_ent > 0:
            prioridad = "P1 • GATILLO INMEDIATO"
            modo_entrada = "50% MARKET + 50% LIMIT (-1.2%)"
            estado_orden = "LISTA_P1"
            accion = "COMPRA_GATILLO_P1"
            limit1 = p_ent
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
            estado_orden = "LISTA_P2"
            accion = "COMPRA_LIMIT_P2"
            limit1 = round(p_ent * 0.990, 8)
            limit2 = round(p_ent * 0.980, 8)
            p2_asignadas += 1
        else:
            prioridad = "P3 • VIGILAR GATILLO 5M"
            modo_entrada = "ESPERAR CRUCE 5M"
            estado_orden = "OBSERVACION_P3"
            accion = "VIGILAR_5M"
            limit1 = round(p_ent * 0.985, 8) if p_ent > 0 else 0.0
            limit2 = round(p_ent * 0.975, 8) if p_ent > 0 else 0.0

        sl = round(p_ent * 0.965, 8) if p_ent > 0 else 0.0
        tp1 = round(p_ent * 1.155, 8) if p_ent > 0 else 0.0
        tp2 = round(p_ent * 1.235, 8) if p_ent > 0 else 0.0
        motivo_pg = f"Fase {it['color']} ({it['ruta_colores']}) • 5m {alin_5m} • BB1H {it['bb_1h']} • {prioridad}"

        orden_pg = construir_orden_unificada(
            orden_id=f"TRR-{fecha_hoy.replace('-', '')}-{idx:02d}",
            carril="TRADER_ROJO_PREGATILLO",
            ticker=tk,
            estado_orden=estado_orden,
            accion=accion,
            prioridad=prioridad,
            modo_entrada=modo_entrada,
            horizonte="Horas / 1 día",
            precio_entrada=p_ent,
            limit_1=limit1,
            limit_2=limit2,
            stop_loss=sl,
            tp1=tp1,
            tp2=tp2,
            var_24h=it["var_24h"],
            vol_usdt=it["vol_usdt"],
            score=it["score_final"],
            blindaje_e1=it["blindaje_e1"],
            bonus_e3=it["bonus_e3"],
            alineacion_5m=alin_5m,
            bb_1h=it["bb_1h"],
            bb_confirmada_comp=bb_comp_ok,
            en_custodia=ya_en_cartera,
            fuente_precio=it["fuente_precio"],
            mercado_vivo_ok=it["mercado_vivo_ok"],
            motivo=motivo_pg,
            ts_art=ts_art,
            ts_utc=ts_utc,
        )
        orden_pg["rank"] = idx
        orden_pg["color"] = it["color"]
        orden_pg["ruta_colores"] = it["ruta_colores"]
        tabla_10_pregatillo.append(orden_pg)

        if prioridad.startswith(("P1", "P2")) and not ya_en_cartera and p_ent > 0:
            ordenes_trader_rojas.append(orden_pg)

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
            "symbol": f"{tk}USDT",
            "cambio_24h": g["cambio_24h"],
            "precio": g["precio"],
            "vol_m": round(a_float(g.get("vol_usdt"), 0.0) / 1_000_000, 2),
            "origen_radar": origen,
            "fuente_precio": "BINANCE_LIVE",
            "mercado_vivo_ok": True,
        })

    ordenes_ejecutables_gestor = ordenes_trader_rojas + ordenes_trader_verdes
    firma_ordenes = firma_ordenes_canonica(ordenes_ejecutables_gestor)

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

    meta_bloque = {
        "schema_version": SCHEMA_VERSION,
        "version": "V6.3-SINGLE-SOURCE-OF-TRUTH",
        "run_id": run_id,
        "actualizado_art": ts_art,
        "actualizado_utc": ts_utc,
        "fecha": fecha_hoy,
        "mercado_vivo_ok": mercado_vivo_global_ok,
        "pares_activos_binance": mercado_info.get("pares_activos_count", 0),
        "firma_ordenes": firma_ordenes,
        "errores_fuentes": list(errores),
    }

    custodia_bloque = {
        "en_custodia_actual": sorted(list(en_custodia)),
        "total_en_custodia": len(en_custodia),
    }

    return {
        **meta_bloque,
        "meta": meta_bloque,
        "custodia": custodia_bloque,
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


def _evaluar_4_normativas_candidata(
    tk: str,
    carril_sugerido: str,
    base_ord: dict,
    vivo: dict,
    det_e2: dict,
    det_5m: dict,
    recurrencia_roja: dict,
    en_custodia: set,
    ts_art: str,
    ts_utc: str,
) -> dict:
    p_ref = a_float(
        vivo.get("precio")
        or (base_ord or {}).get("precio_entrada")
        or (det_e2 or {}).get("precio_entrada"),
        0.0,
    )
    var_24h = a_float(vivo.get("cambio_24h") if vivo else (base_ord or {}).get("var_24h"), 0.0)
    vol_usdt = a_float(vivo.get("vol_usdt") if vivo else (base_ord or {}).get("vol_usdt"), 0.0)

    alin_5m = str((base_ord or {}).get("alineacion_5m") or det_e2.get("alineacion_5m") or det_5m.get("alineacion_5m") or "0/4")
    n_5m, _ = parsear_alineacion_5m(alin_5m)
    vol_5m_mult = a_float(det_e2.get("vol_5m_mult") or det_5m.get("vol_5m_mult"), 0.0)
    taker_buy = a_float(det_e2.get("taker_buy_pct") or det_5m.get("taker_buy_pct"), 0.0)

    bb_1h = str((base_ord or {}).get("bb_1h") or det_e2.get("bb_1h") or det_5m.get("bb_1h") or "-")
    bb_val = extraer_bb_pct(bb_1h)
    bb_ok = (bb_val is None) or (bb_val <= 12.0)

    veces_rojo = int(recurrencia_roja.get(tk, 0))
    ya_custodia = tk in en_custodia
    ya_extendida = var_24h >= MAX_VAR_24H_TECHO_SIN_RETROCESO
    alerta_recurrencia_2 = (carril_sugerido == "ROJO_5M") and (veces_rojo == 2)

    if carril_sugerido == "ROJO_5M":
        gatillo_fuerte = (n_5m >= 2) or (vol_5m_mult >= 1.50)
        if ya_extendida:
            modo_ent = "LIMIT RETROCESO (-2.5% / -4.0%)"
            p_ent = round(p_ref * 0.975, 8) if p_ref > 0 else 0.0
            lim1 = round(p_ref * 0.975, 8) if p_ref > 0 else 0.0
            lim2 = round(p_ref * 0.960, 8) if p_ref > 0 else 0.0
            estado_prep = "ESPERAR_RETROCESO"
        elif gatillo_fuerte and bb_ok:
            modo_ent = "GATILLO 5M + LIMIT (-1.2%)"
            p_ent = round(p_ref, 8) if p_ref > 0 else 0.0
            lim1 = round(p_ref, 8) if p_ref > 0 else 0.0
            lim2 = round(p_ref * 0.988, 8) if p_ref > 0 else 0.0
            estado_prep = "LISTA_PARA_ENTRAR"
        else:
            modo_ent = "LIMIT SOPORTE TÁCTICO (-1.5% / -2.5%)"
            p_ent = round(p_ref * 0.985, 8) if p_ref > 0 else 0.0
            lim1 = round(p_ref * 0.985, 8) if p_ref > 0 else 0.0
            lim2 = round(p_ref * 0.975, 8) if p_ref > 0 else 0.0
            estado_prep = "RELEVO_CALCULADO"

        sl = round(p_ent * 0.965, 8) if p_ent > 0 else 0.0
        tp1 = round(p_ent * 1.155, 8) if p_ent > 0 else 0.0
        tp2 = round(p_ent * 1.235, 8) if p_ent > 0 else 0.0
        horizonte = "Intradía / Horas (ventana rápida 5m)"
    else:
        modo_ent = "LIMIT ESCALONADA SOPORTE (-1.5% / -3.0%)"
        p_ent = round(a_float((base_ord or {}).get("precio_entrada"), p_ref), 8)
        lim1 = round(p_ent * 0.985, 8) if p_ent > 0 else 0.0
        lim2 = round(p_ent * 0.970, 8) if p_ent > 0 else 0.0
        sl = round(p_ent * 0.958, 8) if p_ent > 0 else 0.0
        tp1 = round(p_ent * 1.12, 8) if p_ent > 0 else 0.0
        tp2 = round(p_ent * 1.20, 8) if p_ent > 0 else 0.0
        horizonte = str((base_ord or {}).get("horizonte") or "2-5 días")
        estado_prep = "LISTA_PARA_ENTRAR"

    score_base = a_float((base_ord or {}).get("score_final") or (base_ord or {}).get("score"), 75.0)
    if veces_rojo == 1 or veces_rojo >= 5:
        score_base = min(99.9, score_base + 2.5)
    if alerta_recurrencia_2:
        score_base = max(0.0, score_base - 5.0)
    if ya_extendida:
        score_base = max(0.0, score_base - 4.0)

    notas_normativas = [
        f"N1: {'Retroceso exigido (24h +' + f'{var_24h:.1f}%)' if ya_extendida else 'Base/Compresión válida (24h ' + f'{var_24h:+.1f}%)'}",
        f"N2: 5m={alin_5m} | Vol5m={vol_5m_mult:.2f}x | TakerBuy={taker_buy:.1f}%",
        f"N3: Custodia={'SI' if ya_custodia else 'NO'} | VecesROJO={veces_rojo}{(' [CAUTELA 2ª]' if alerta_recurrencia_2 else '')}",
        f"N4: Carril={carril_sugerido}",
    ]

    return {
        "ticker": tk,
        "symbol": f"{tk}USDT",
        "carril": carril_sugerido,
        "estado_preparacion": estado_prep,
        "habilitada_trader": (not ya_custodia) and (p_ent > 0) and (sl > 0) and (tp1 > p_ent),
        "en_custodia": ya_custodia,
        "precio_mercado": round(p_ref, 8),
        "precio_entrada_calculado": p_ent,
        "precio_entrada": p_ent,
        "limit_1": lim1,
        "limit_2": lim2,
        "stop_loss": sl,
        "tp1": tp1,
        "tp2": tp2,
        "horizonte": horizonte,
        "modo_entrada": modo_ent,
        "score_asistente_jefe": round(score_base, 1),
        "var_24h": round(var_24h, 2),
        "vol_usdt": round(vol_usdt, 2),
        "alineacion_5m": alin_5m,
        "bb_1h": bb_1h,
        "veces_rojo": veces_rojo,
        "alerta_recurrencia_2": alerta_recurrencia_2,
        "normativas": notas_normativas,
        "resumen_pase": " • ".join(notas_normativas),
        "timestamp_art": ts_art,
        "timestamp_utc": ts_utc,
    }


def construir_pase_asistente_jefe_a_trader(
    decision: dict, e2: dict, en_custodia: set, mercado_info: dict, errores: list
) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    ts_utc = ahora_utc().strftime("%Y-%m-%dT%H:%M:%SZ")

    mapa_vivo = mercado_info.get("mapa_vivo") or {}
    mapa_e2_det = e2.get("mapa_e2_detalle") or {}
    mapa_5m = e2.get("mapa_5m") or {}
    recurrencia_roja = e2.get("recurrencia_roja") or {}
    caida_libre = e2.get("caida_libre") or set()

    candidatas_servidas = []
    vistos = set()

    for o in decision.get("ordenes_ejecutables") or []:
        tk = normalizar_ticker((o or {}).get("ticker"))
        if not tk or tk in vistos or tk in caida_libre or tk in en_custodia:
            continue
        vistos.add(tk)
        carril_s = "ROJO_5M" if "ROJ" in str((o or {}).get("carril") or "") else "VERDE_SOPORTE"
        candidatas_servidas.append(
            _evaluar_4_normativas_candidata(
                tk,
                carril_s,
                o,
                mapa_vivo.get(tk, {}),
                mapa_e2_det.get(tk, {}),
                mapa_5m.get(tk, {}),
                recurrencia_roja,
                en_custodia,
                ts_art,
                ts_utc,
            )
        )

    candidatos_respaldo = (
        [x.get("ticker") for x in (decision.get("etapa_4_mesa_trader_rojas", {}).get("top_10_priorizadas") or [])]
        + [x.get("ticker") for x in (decision.get("etapa_2_preexplosion", {}).get("pool_verde_continuo") or [])]
        + [x.get("ticker") for x in (decision.get("etapa_1_cazador_top10") or [])]
        + list(mapa_vivo.keys())
    )
    for raw_tk in candidatos_respaldo:
        if len(candidatas_servidas) >= max(MIN_RELEVOS_LISTOS + 2, 6):
            break
        tk = normalizar_ticker(raw_tk)
        if not tk or tk in vistos or tk in caida_libre or tk in en_custodia:
            continue
        vivo = mapa_vivo.get(tk, {})
        if a_float(vivo.get("precio"), 0.0) <= 0:
            continue
        vistos.add(tk)
        es_rojo = any(x.get("ticker") == tk for x in (decision.get("etapa_2_preexplosion", {}).get("rojas") or []))
        carril_s = "ROJO_5M" if es_rojo else "VERDE_SOPORTE"
        candidatas_servidas.append(
            _evaluar_4_normativas_candidata(
                tk,
                carril_s,
                {},
                vivo,
                mapa_e2_det.get(tk, {}),
                mapa_5m.get(tk, {}),
                recurrencia_roja,
                en_custodia,
                ts_art,
                ts_utc,
            )
        )

    candidatas_servidas.sort(
        key=lambda x: (
            not x.get("habilitada_trader", False),
            x.get("alerta_recurrencia_2", False),
            -a_float(x.get("score_asistente_jefe"), 0.0),
            -a_float(x.get("vol_usdt"), 0.0),
        )
    )

    moneda_principal = candidatas_servidas[0] if candidatas_servidas else None
    relevos_listos = candidatas_servidas[1:] if len(candidatas_servidas) > 1 else []

    pase = {
        "schema_version": SCHEMA_VERSION,
        "rol": "ASISTENTE_Y_JEFE_A_TRADER",
        "run_id": decision.get("run_id"),
        "actualizado_art": ts_art,
        "actualizado_utc": ts_utc,
        "fuente_matriz_firma": decision.get("firma_ordenes"),
        "excel_preexplosion_corroborado": e2.get("fuente_excel") or "",
        "minimo_relevos_exigidos": MIN_RELEVOS_LISTOS,
        "relevos_disponibles_count": len(relevos_listos),
        "relevos_suficientes": len(relevos_listos) >= MIN_RELEVOS_LISTOS,
        "vigilancia_continua_activa": True,
        "moneda_principal": moneda_principal,
        "relevos_listos": relevos_listos,
        "todas_servidas": candidatas_servidas,
    }

    escribir_json_atomico(JSON_PASE_TRADER, pase, errores)
    return pase


def generar_excel_matriz_maestra(decision: dict, errores: list) -> str:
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
    hdr1 = ["Rank", "Etiqueta Embudo", "Moneda", "Blindaje %", "Precio Actual ($)", "Var 24h %", "Volumen 24h ($M)", "Estructura 1D", "Horizonte", "Estado Custodia", "Fuente Precio"]
    _estilizar_cabecera(ws1, f"1. ETAPA 1 • CAZADOR TÁCTICO: TOP 10 FILTRADAS -> 5 PASAN A PRE-EXPLOSIÓN ({decision['actualizado_art']})", hdr1)
    for idx, it in enumerate(decision["etapa_1_cazador_top10"], start=4):
        ws1.cell(idx, 1, it["rank"])
        ws1.cell(idx, 2, it["etiqueta"])
        ws1.cell(idx, 3, it["ticker"])
        ws1.cell(idx, 4, it["blindaje_pct"])
        cp = ws1.cell(idx, 5, it["precio_actual"])
        cv = ws1.cell(idx, 6, round(it["var_24h"] / 100.0, 4))
        ws1.cell(idx, 7, round(a_float(it.get("vol_usdt"), 0.0) / 1_000_000, 2))
        ws1.cell(idx, 8, it["estructura_1d"])
        ws1.cell(idx, 9, it["ventana_dias"])
        ws1.cell(idx, 10, "🔒 EN CARTERA" if it["en_custodia"] else "LIBRE")
        ws1.cell(idx, 11, it.get("fuente_precio", "BINANCE_LIVE"))
        cp.number_format = "$#,##0.00000"
        cv.number_format = "+0.00%;-0.00%;0.00%"
        fl = fill_gold if it["elegida_top5"] else fill_green
        for ci in range(1, len(hdr1) + 1):
            c = ws1.cell(idx, ci)
            c.fill, c.border = fl, border
            c.font = font_bold if ci in (2, 3, 4) else font_body

    ws2 = wb.create_sheet("2_ETAPA2_POOL_VERDE_SEMAFORO")
    hdr2 = ["Moneda", "Fase Actual", "Marca Top 5 E1", "Días en Seguimiento", "Precio Ingreso ($)", "Precio Actual ($)", "Var Acumulada %", "Blindaje E1 %", "Estructura 1D", "Fuente Precio"]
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
                "fuente_precio": a.get("fuente_precio", "BINANCE_LIVE"),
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
                "fuente_precio": r.get("fuente_precio", "BINANCE_LIVE"),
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
        cv = ws2.cell(idx, 7, round(a_float(it.get("var_desde_ingreso_pct"), 0.0) / 100.0, 4))
        ws2.cell(idx, 8, it.get("blindaje_e1", 0))
        ws2.cell(idx, 9, it.get("estructura_1d", "Suelo / Base 1d"))
        ws2.cell(idx, 10, it.get("fuente_precio", "BINANCE_LIVE"))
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

    tmp_xlsx = f"{EXCEL_MATRIZ_MAESTRA}.{os.getpid()}.{uuid.uuid4().hex[:8]}.tmp.xlsx"
    try:
        wb.save(tmp_xlsx)
        with open(tmp_xlsx, "r+b") as f_xlsx:
            f_xlsx.flush()
            os.fsync(f_xlsx.fileno())
        os.replace(tmp_xlsx, EXCEL_MATRIZ_MAESTRA)
    except Exception as e:
        errores.append(f"Error guardado atómico Excel ({EXCEL_MATRIZ_MAESTRA}): {e}")
        try:
            if os.path.exists(tmp_xlsx):
                os.remove(tmp_xlsx)
            wb.save(EXCEL_MATRIZ_MAESTRA)
        except Exception:
            pass
    return EXCEL_MATRIZ_MAESTRA


def _parsear_topic_id() -> int:
    raw = (os.getenv("TELEGRAM_TOPIC_ID") or TELEGRAM_TOPIC_ID or "33812").strip()
    try:
        return int(raw)
    except ValueError:
        return 33812


def enviar_telegram_texto(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not texto:
        return
    tid = _parsear_topic_id()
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
    if not TELEGRAM_BOT_TOKEN or not ruta or not os.path.exists(ruta):
        return
    tid = _parsear_topic_id()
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

    estado_vivo_txt = "🟢 LIVE" if decision.get("mercado_vivo_ok") else "⚠️ RESPALDO"

    msg = (
        f"🧠 <b>MATRIZ CENTRAL V6.3 • TABLERO EJECUTIVO (5 ETAPAS)</b>\n"
        f"📅 <code>{ts}</code> | {estado_vivo_txt} | 🎯 Órdenes listas Traders: <b>{decision['ordenes_listas_count']}</b> "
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


MATRIZ_TICK_SEC = max(2.0, a_float(os.getenv("MATRIZ_TICK_SEC"), 15.0))
MATRIZ_REPORT_SEC = max(10.0, a_float(os.getenv("MATRIZ_REPORT_SEC"), 900.0))


def ejecutar_ciclo_matriz_vivo(actualizar_excel: bool = True):
    with _MATRIZ_LOCK:
        inicio = ahora_art()
        run_id = f"RUN-{ahora_utc().strftime('%Y%m%dT%H%M%SZ')}-{uuid.uuid4().hex[:6]}"
        errores = []

        mercado_info = obtener_mercado_vivo()
        errores.extend(mercado_info.get("errores_red") or [])

        e1 = cargar_etapa_1(errores)
        e2 = cargar_etapa_2(errores)
        e3 = cargar_etapa_3(errores)
        en_custodia = cargar_en_custodia(errores)

        decision = construir_matriz_5_etapas(e1, e2, e3, en_custodia, mercado_info, run_id, errores)
        pase_trader = construir_pase_asistente_jefe_a_trader(decision, e2, en_custodia, mercado_info, errores)

        estado_espejo = {
            "schema_version": decision["schema_version"],
            "version": decision["version"],
            "run_id": decision["run_id"],
            "actualizado_art": decision["actualizado_art"],
            "actualizado_utc": decision["actualizado_utc"],
            "fecha": decision["fecha"],
            "mercado_vivo_ok": decision["mercado_vivo_ok"],
            "firma_ordenes": decision["firma_ordenes"],
            "meta": decision["meta"],
            "custodia": decision["custodia"],
            "ordenes_listas_count": decision["ordenes_listas_count"],
            "ordenes_rojas_count": decision["ordenes_rojas_count"],
            "ordenes_verdes_count": decision["ordenes_verdes_count"],
            "ordenes_ejecutables": decision["ordenes_ejecutables"],
            "en_custodia_actual": decision["en_custodia_actual"],
            "resumen_jefe": decision["resumen_jefe"],
            "pase_trader_archivo": JSON_PASE_TRADER,
            "relevos_disponibles_count": pase_trader.get("relevos_disponibles_count", 0),
            "errores_fuentes": decision["errores_fuentes"],
        }

        escribir_json_atomico(JSON_CEREBRO_CENTRAL, decision, errores)
        escribir_json_atomico(JSON_ESTADO_CENTRAL, estado_espejo, errores)

        ruta_excel = _ULTIMA_DECISION_VIVA.get("ruta_excel") or buscar_archivo(EXCEL_MATRIZ_MAESTRA)
        if actualizar_excel or not ruta_excel:
            ruta_excel = generar_excel_matriz_maestra(decision, errores)

        snapshot_vivo = {
            "rol_motor": "MATRIZ_VIVO_SIN_BLOQUEO",
            "run_id": run_id,
            "actualizado_art": decision["actualizado_art"],
            "actualizado_utc": decision["actualizado_utc"],
            "mercado_vivo_ok": decision["mercado_vivo_ok"],
            "firma_ordenes": decision["firma_ordenes"],
            "ordenes_listas_count": decision["ordenes_listas_count"],
            "ordenes_rojas_count": decision["ordenes_rojas_count"],
            "ordenes_verdes_count": decision["ordenes_verdes_count"],
            "relevos_disponibles_count": pase_trader.get("relevos_disponibles_count", 0),
            "errores_count": len(errores),
        }
        escribir_json_atomico(JSON_REPORTE_VIVO_MATRIZ, snapshot_vivo, errores)

        _ULTIMA_DECISION_VIVA["decision"] = decision
        _ULTIMA_DECISION_VIVA["ruta_excel"] = ruta_excel
        _ULTIMA_DECISION_VIVA["inicio"] = inicio
        _ULTIMA_DECISION_VIVA["pase_trader"] = pase_trader
        return decision, ruta_excel, errores


def generar_reporte_informativo_matriz(firma_previa: str = "", forzar_envio: bool = False) -> str:
    with _MATRIZ_LOCK:
        decision = _ULTIMA_DECISION_VIVA.get("decision")
        ruta_excel = _ULTIMA_DECISION_VIVA.get("ruta_excel") or buscar_archivo(EXCEL_MATRIZ_MAESTRA)
        inicio = _ULTIMA_DECISION_VIVA.get("inicio") or ahora_art()

    if not isinstance(decision, dict) or not decision:
        decision = cargar_json(JSON_CEREBRO_CENTRAL, [])
    if not isinstance(decision, dict) or not decision:
        return ""

    firma_actual = str(decision.get("firma_ordenes") or "").strip()
    es_manual = os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch"
    es_hora_en_punto = inicio.minute < 15
    hubo_cambios = bool(firma_actual and firma_actual != firma_previa)

    if forzar_envio or es_manual or es_hora_en_punto or hubo_cambios:
        publicar_reporte_5_etapas(decision, ruta_excel)
    else:
        print("🔕 Reporte informativo en modo lectura: sin envío Telegram fuera de ventana/cambio.")
    return firma_actual


def iniciar_matriz_en_vivo(
    tick_sec: float = MATRIZ_TICK_SEC,
    report_sec: float = MATRIZ_REPORT_SEC,
    duracion_sec: float = 0.0,
) -> None:
    stop_event = threading.Event()
    estado_previo = cargar_json(JSON_ESTADO_CENTRAL, [])
    firma_ref = str((estado_previo or {}).get("firma_ordenes") or "").strip()

    def _bucle_vivo():
        ciclos = 0
        while not stop_event.is_set():
            t0 = time.monotonic()
            try:
                ciclos += 1
                actualizar_xl = (ciclos % 20 == 0)
                ejecutar_ciclo_matriz_vivo(actualizar_excel=actualizar_xl)
            except Exception as exc:
                print(f"⚠️ Error no fatal en ciclo vivo Matriz Central: {exc}")
            restante = max(0.5, tick_sec - (time.monotonic() - t0))
            stop_event.wait(restante)

    def _bucle_reporte():
        nonlocal firma_ref
        while not stop_event.is_set():
            stop_event.wait(max(5.0, report_sec))
            if stop_event.is_set():
                break
            try:
                nueva_firma = generar_reporte_informativo_matriz(firma_previa=firma_ref, forzar_envio=True)
                if nueva_firma:
                    firma_ref = nueva_firma
            except Exception as exc:
                print(f"⚠️ Aviso no fatal en reporte informativo Matriz Central: {exc}")

    h_vivo = threading.Thread(target=_bucle_vivo, name="MatrizVivoLoop", daemon=True)
    h_rep = threading.Thread(target=_bucle_reporte, name="MatrizReporteInfoLoop", daemon=True)
    h_vivo.start()
    h_rep.start()
    print(f"🟢 Matriz Central en vivo iniciada (tick={tick_sec}s | reporte_info={report_sec}s).")
    try:
        if duracion_sec > 0:
            time.sleep(duracion_sec)
        else:
            while not stop_event.is_set():
                time.sleep(1.0)
    finally:
        stop_event.set()
        h_vivo.join(timeout=5.0)
        h_rep.join(timeout=5.0)


def main():
    inicio = ahora_art()
    run_id = f"RUN-{ahora_utc().strftime('%Y%m%dT%H%M%SZ')}-{uuid.uuid4().hex[:6]}"
    print(f"🧠 EJECUTANDO BOT MATRIZ CENTRAL V6.3 ({run_id}) - {inicio.strftime('%Y-%m-%d %H:%M:%S')} ART")

    errores = []
    estado_previo = cargar_json(JSON_ESTADO_CENTRAL, errores)
    firma_previa = str(estado_previo.get("firma_ordenes") or "").strip()
    if not firma_previa and estado_previo.get("ordenes_ejecutables"):
        firma_previa = firma_ordenes_canonica(estado_previo.get("ordenes_ejecutables"))

    modo_continuo = (os.getenv("MATRIZ_CONTINUO") or "0").strip() in {"1", "true", "TRUE", "yes"}
    duracion_seg = a_float(os.getenv("MATRIZ_RUN_SECONDS"), 0.0)

    decision, ruta_excel, errores_ciclo = ejecutar_ciclo_matriz_vivo(actualizar_excel=True)
    errores.extend(errores_ciclo)
    print(
        f"✅ Corte completado -> Live: {decision['mercado_vivo_ok']} | "
        f"Pool Verde: {len(decision['etapa_2_preexplosion']['pool_verde_continuo'])} | "
        f"Órdenes Verdes (Días): {len(decision['etapa_3_mesa_trader_verdes'])} | "
        f"Órdenes Rojas P1/P2 (Horas): {len(decision['etapa_4_mesa_trader_rojas']['ordenes_listas_p1_p2'])}"
    )

    generar_reporte_informativo_matriz(firma_previa=firma_previa, forzar_envio=False)

    if modo_continuo:
        iniciar_matriz_en_vivo(
            tick_sec=MATRIZ_TICK_SEC,
            report_sec=MATRIZ_REPORT_SEC,
            duracion_sec=duracion_seg,
        )

    if errores:
        print(f"⚠️ Avisos/errores registrados en el corte ({len(errores)}): {errores}")
    print("🏁 Matriz Central V6.3 finalizada con éxito.")


if __name__ == "__main__":
    main()
