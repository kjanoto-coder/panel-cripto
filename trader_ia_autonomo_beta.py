#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA • CADENA ASISTENTE + JEFE -> TRADER
Objetivo: Recopilar y filtrar EXCLUSIVAMENTE monedas con dato PRE-GATILLO y COMPRIMIDAS
desde Matriz Central y Bot Pre-Explosión, dejarlas listas para ENTRADA o SALIDA del Trader,
y consultar Binance SOLO como espejo de precio de esas monedas aprobadas.
Versión: BETA-7.0-PREGATILLO-COMPRIMIDAS-UNIFICADO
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
VERSION_BOT = "BETA-7.0-PREGATILLO-COMPRIMIDAS-UNIFICADO"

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

# Regla central: operar solo monedas marcadas como pre_gatillo y/o comprimidas desde la cadena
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

STOP_PERDIDA_AUTO_PCT = float(os.getenv("STOP_PERDIDA_AUTO_PCT") or 0.3)
BLINDAJE_PISO_REAL_PCT = float(os.getenv("BLINDAJE_PISO_REAL_PCT") or 0.2)
MAX_RETROCESO_PICO_PCT = float(os.getenv("MAX_RETROCESO_PICO_PCT") or 0.3)
TECHO_CAMBIO_24H_ENTRADA_PCT = float(os.getenv("TECHO_CAMBIO_24H_ENTRADA_PCT") or 11.5)
RSI_5M_MINIMO_IMPULSO = float(os.getenv("RSI_5M_MINIMO_IMPULSO") or 35.0)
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
    descartadas_sin_senal = []

    def _procesar_item(item: dict, rama_default: str, origen_base: str, forzar_pre: bool = False):
        if not isinstance(item, dict):
            return
        tk = normalizar_ticker(item.get("ticker") or item.get("symbol") or item.get("moneda"))
        if not tk:
            return

        pre_ok = _es_pre_gatillo(item, forzar_pre=forzar_pre)
        comp_ok = _es_comprimida(item)

        if EXIGIR_PREGATILLO_O_COMPRIMIDA and not (pre_ok or comp_ok):
            descartadas_sin_senal.append(tk)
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
            "horizonte": str(item.get("horizonte") or ("Intradía / Gatillo" if pre_ok else "2-5 días")),
            "origen_jefe": f"[ASISTENTE+JEFE:{condicion_str}] {origen_base}",
            "listo_para_trader": True,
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

    lista_rojas = sorted(
        [rojas_listas[t] for t in orden_rojas],
        key=lambda x: (-x["score"], x["ticker"]),
    )
    lista_verdes = sorted(
        [verdes_listas[t] for t in orden_verdes],
        key=lambda x: (-x["score"], x["ticker"]),
    )
    habilitados = list(dict.fromkeys([x["ticker"] for x in lista_rojas] + [x["ticker"] for x in lista_verdes]))

    return {
        "rojas": lista_rojas[:12],
        "verdes": lista_verdes[:12],
        "habilitados": habilitados,
        "descartadas_sin_pregatillo_ni_compresion": sorted(list(set(descartadas_sin_senal))),
    }


def consultar_precios_espejo_binance(session: requests.Session, tickers_habilitados: list) -> dict:
    """
    TRADER / ESPEJO DE PRECIO:
    Consulta Binance ÚNICAMENTE para las monedas ya aprobadas por Asistente + Jefe.
    No busca ni incorpora monedas nuevas desde Binance.
    """
    objetivos = [normalizar_ticker(t) for t in (tickers_habilitados or [])]
    objetivos = [t for t in dict.fromkeys(objetivos) if t]
    if not objetivos:
        return {"mapa": {}, "ganadoras_vivo": [], "live_ok": False}

    objetivos_set = set(objetivos)
    tickers_raw = []
    for base in BINANCE_BASE_URLS:
        try:
            if len(objetivos) <= 20:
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
        rango_24h = max(high_24h - low_24h, 1e-12)
        pos_rango = max(0.0, min(1.0, (precio - low_24h) / rango_24h))

        item = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "precio": precio,
            "bid": bid,
            "ask": ask,
            "high_24h": high_24h,
            "low_24h": low_24h,
            "pos_rango_24h": round(pos_rango, 4),
            "spread_pct": spread_pct,
            "cambio_24h": pct_24h,
            "vol_usdt": vol_usdt,
        }
        mapa[tk] = item
        if pct_24h >= 8.0 and vol_usdt >= 100_000.0:
            ganadoras.append(item)

    ganadoras.sort(key=lambda x: (-x["cambio_24h"], -x["vol_usdt"]))
    return {"mapa": mapa, "ganadoras_vivo": ganadoras[:12], "live_ok": bool(mapa)}


def preparar_ordenes_trader(paquete_jefe: dict, mapa_mercado: dict) -> dict:
    """
    Arma los paquetes finales de ENTRADA y SALIDA listos para el Trader
    con el precio en vivo de Binance ya acoplado.
    """
    rojas_finales = []
    for item in (paquete_jefe.get("rojas") or []):
        tk = item["ticker"]
        m = mapa_mercado.get(tk) or {}
        precio = a_float(m.get("precio"), a_float(item.get("precio_ref"), 0.0))
        if precio <= 0:
            continue
        p_ent = round(precio, 8)
        sl = round(p_ent * (1.0 - STOP_PERDIDA_AUTO_PCT / 100.0), 8)
        tp1 = round(p_ent * 1.10, 8)
        tp2 = round(p_ent * 1.18, 8)
        rojas_finales.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": "ROJO",
            "score": item["score"],
            "alineacion_5m": item["alineacion_5m"],
            "bb_1h": item["bb_1h"],
            "en_pre_gatillo": item["es_pre_gatillo"],
            "es_comprimida": item["es_comprimida"],
            "condicion_jefe": item["condicion_jefe"],
            "precio_entrada": p_ent,
            "precio_actual": p_ent,
            "stop_loss": sl,
            "tp1": tp1,
            "tp2": tp2,
            "plan_salida_trader": f"Salida escalonada 40/30/30 | Stop -{STOP_PERDIDA_AUTO_PCT:.2f}% | Blindaje +{BLINDAJE_PISO_REAL_PCT:.2f}% | TP1 ${tp1}",
            "spread_pct": a_float(m.get("spread_pct"), 0.0),
            "var_24h": a_float(m.get("cambio_24h"), 0.0),
            "vol_usdt": a_float(m.get("vol_usdt"), 0.0),
            "horizonte": item["horizonte"],
            "origen_senal": item["origen_jefe"],
        })

    verdes_finales = []
    for item in (paquete_jefe.get("verdes") or []):
        tk = item["ticker"]
        m = mapa_mercado.get(tk) or {}
        precio = a_float(m.get("precio"), a_float(item.get("precio_ref"), 0.0))
        if precio <= 0:
            continue
        p_ent = round(precio, 8)
        piso = round(p_ent * (1.0 + BLINDAJE_PISO_REAL_PCT / 100.0), 8)
        tp1 = round(p_ent * 1.10, 8)
        tp2 = round(p_ent * 1.18, 8)
        verdes_finales.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": "VERDE",
            "score": item["score"],
            "alineacion_5m": item["alineacion_5m"],
            "bb_1h": item["bb_1h"],
            "en_pre_gatillo": item["es_pre_gatillo"],
            "es_comprimida": item["es_comprimida"],
            "condicion_jefe": item["condicion_jefe"],
            "precio_entrada": p_ent,
            "precio_actual": p_ent,
            "stop_loss": piso,
            "tp1": tp1,
            "tp2": tp2,
            "plan_salida_trader": f"Salida escalonada 40/30/30 | Piso +{BLINDAJE_PISO_REAL_PCT:.2f}% | Corte pico -{MAX_RETROCESO_PICO_PCT:.2f}% | TP1 ${tp1}",
            "spread_pct": a_float(m.get("spread_pct"), 0.0),
            "var_24h": a_float(m.get("cambio_24h"), 0.0),
            "vol_usdt": a_float(m.get("vol_usdt"), 0.0),
            "horizonte": item["horizonte"],
            "origen_senal": item["origen_jefe"],
        })

    return {"rojas": rojas_finales, "verdes": verdes_finales}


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
    _banner(ws1, f"VIÑETA 1A • 3 TRADERS VERDES (LISTOS PARA ENTRADA/SALIDA DEL TRADER) • {ts_art}", 10, row=1)
    _headers(ws1, [
        "Trader", "Estado", "Moneda", "Entrada ($)", "Actual ($)",
        "PnL Vivo ($)", "Piso / Stop ($)", "Escalón TP1 ($)", "Relevo", "Plan de Salida Trader"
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
                a_float(tr.get("tp1"), 0.0),
                tr.get("siguiente_relevo", ""),
                tr.get("plan_salida", ""),
            ],
            fill=fill_verde,
            alineaciones={3: align_center},
        )

    _banner(ws1, "RADAR 10 • PRE-GATILLO / COMPRIMIDAS VERDES ASISTENTE + JEFE", 10, row=9)
    _headers(ws1, [
        "#", "Moneda", "Condición Jefe", "Aprobada", "Horizonte",
        "Precio Actual ($)", "Piso ($)", "TP1 ($)", "Var 24h %", "Score"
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
                    a_float(item.get("tp1"), 0.0),
                    a_float(item.get("var_24h"), 0.0) / 100.0,
                    a_float(item.get("blindaje"), 0.0),
                ],
                formatos={9: "+0.00%;-0.00%;0.00%"},
                alineaciones={1: align_center, 2: align_center, 4: align_center},
            )
    else:
        _fila(ws1, 11, ["Sin monedas verdes con pre-gatillo/compresión en este ciclo."] + [None] * 9)

    _anchos(ws1, {
        "A": 22, "B": 28, "C": 32, "D": 14, "E": 22,
        "F": 16, "G": 15, "H": 16, "I": 14, "J": 52
    })

    # 2. 2_GRUPO_TRADER_ROJO
    ws2 = wb.create_sheet("2_GRUPO_TRADER_ROJO")
    ws2.views.sheetView[0].showGridLines = True
    _banner(
        ws2,
        f"VIÑETA 2 • GRUPO TRADER ROJO (LISTO PARA ENTRADA/SALIDA • CORTE -{STOP_PERDIDA_AUTO_PCT:.2f}% • ESCALONADA 40/30/30) • {ts_art}",
        15,
        row=1,
    )
    _headers(ws2, [
        "Trader", "Estado / Condición", "Moneda", "% Vivo", "Entrada ($)",
        "Pico Subida ($)", "Max Subida %", "Retroceso Pico %", "Actual ($)",
        "Stop / Corte ($)", "TP1 ($)", "TP2 ($)", "Atribución",
        "Paso +1 (Relevo)", "Plan Salida Trader"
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
                a_float(tr.get("tp1"), 0.0),
                a_float(tr.get("tp2"), 0.0),
                tr.get("atribucion", "EN_REGLA"),
                tr.get("siguiente_relevo", ""),
                tr.get("plan_escalonado", ""),
            ],
            fill=fill_amarillo,
            alineaciones={3: align_center, 4: align_center, 13: align_center},
        )

    _anchos(ws2, {
        "A": 18, "B": 34, "C": 12, "D": 10, "E": 14,
        "F": 16, "G": 14, "H": 16, "I": 14, "J": 16,
        "K": 14, "L": 14, "M": 14, "N": 38, "O": 50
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
    _banner(ws4, f"VIÑETA 4 • CALCULADORA Y RESUMEN DE CADENA ASISTENTE + JEFE -> TRADER • {ts_art}", 2, row=1)
    _headers(ws4, ["Métrica / Parámetro", "Valor"], row=3)

    v4 = est.get("vineta_4_aprendizaje_y_calculadora") or {}
    apr = v4.get("aprendizaje") or {}
    calc = v4.get("calculadora_meta") or {}
    paquete = est.get("paquete_asistente_jefe") or {}

    filas_v4 = [
        ("Versión Activa", apr.get("version_activa", VERSION_BOT)),
        ("Filtro Asistente + Jefe", "PRE_GATILLO y/o COMPRIMIDA (Estricta)" if EXIGIR_PREGATILLO_O_COMPRIMIDA else "ABIERTA"),
        ("Fuente Matriz Central", paquete.get("origen_matriz", "NO_DISPONIBLE")),
        ("Fuente Pre-Explosión", paquete.get("origen_preexp", "NO_DISPONIBLE")),
        ("Monedas Listas para Trader", ", ".join(paquete.get("habilitados") or []) or "NINGUNA"),
        ("Descartadas (Sin Pre-Gatillo / Compresión)", ", ".join(paquete.get("descartadas") or []) or "NINGUNA"),
        ("Corte Máximo / Blindaje", f"Corte -{STOP_PERDIDA_AUTO_PCT:.2f}% | Blindaje +{BLINDAJE_PISO_REAL_PCT:.2f}% | Veto {MAX_CORTES_VETO_MONEDA} cortes"),
        ("Salida Trader", "ESCALONADA 40/30/30 + trailing pico"),
        ("Capital Base Activo ($)", a_float(calc.get("capital_base_usd"), CAPITAL_BASE_USD)),
        ("Capital por Trader ($)", a_float(calc.get("capital_por_trader_usd"), ASIGNACION_USD_DEFAULT)),
        ("Meta Referencia Semanal ($)", a_float(calc.get("meta_semanal_usd"), META_SEMANAL_USD)),
        ("Ganancia Neta Semana ($)", a_float(calc.get("pnl_neto_semana_usd"), 0.0)),
        ("Faltante para Meta ($)", a_float(calc.get("faltante_para_meta_usd"), META_SEMANAL_USD)),
        ("Sugerencia Principal IA", calc.get("sugerencia_principal_ia", "")),
    ]
    for idx_r, (k, v) in enumerate(filas_v4, 4):
        _fila(ws4, idx_r, [k, v], fill=fill_amarillo, alineaciones={2: align_left})

    _anchos(ws4, {"A": 44, "B": 78})

    # 5. 5_EJECUCION_PRE_GATILLO
    ws5 = wb.create_sheet("5_EJECUCION_PRE_GATILLO")
    ws5.views.sheetView[0].showGridLines = True
    _banner(ws5, "VIÑETA 5 • HISTORIAL DE ENTRADAS, SALIDAS Y ROTACIONES DEL TRADER", 12, row=1)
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
        "A": 24, "B": 16, "C": 12, "D": 20, "E": 19,
        "F": 14, "G": 16, "H": 14, "I": 16, "J": 12, "K": 13, "L": 68
    })

    # 6. 6_OBSERVACION_POST_CIERRE
    ws6 = wb.create_sheet("6_OBSERVACION_POST_CIERRE")
    ws6.views.sheetView[0].showGridLines = True
    _banner(ws6, "VIÑETA 6 • OBSERVACIÓN POST-CIERRE", 13, row=1)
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
        "G": 20, "H": 20, "I": 20, "J": 18, "K": 18, "L": 24, "M": 42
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
        f"  • {t.get('trader')}: {t.get('ticker')} ({t.get('estado')}) | Ent={t.get('precio_entrada')} TP1={t.get('tp1')} SL={t.get('stop_loss')} | Rel={t.get('siguiente_relevo')}"
        for t in rojas
    ]
    lineas_v = [
        f"  • {t.get('trader')}: {t.get('ticker')} ({t.get('estado')}) | Ent={t.get('precio_entrada')} TP1={t.get('tp1')} Piso={t.get('stop_loss')} | Rel={t.get('siguiente_relevo')}"
        for t in verdes
    ]
    destino_tg = f"{TELEGRAM_CHAT_ID} (topic {TELEGRAM_TOPIC_ID})" if TELEGRAM_TOPIC_ID else TELEGRAM_CHAT_ID
    habilitados_txt = ", ".join(paquete.get("habilitados") or []) or "ninguna"
    return (
        f"TRADER IA AUTÓNOMO [{est.get('version')}] • {est.get('actualizado_art')} • Ciclo #{ciclo}\n"
        f"Asistente+Jefe (Pre-Gatillo/Comprimidas): [{habilitados_txt}]\n"
        f"Acción Trader: {detalle_accion or 'Listo para entrada/salida'}\n"
        f"Binance Espejo: {((est.get('fuentes_vivo') or {}).get('binance_live_ok'))} | "
        f"Excel: {ARCHIVO_EXCEL_REGISTRO} | Telegram ({destino_tg}): {'OK' if tg_ok else 'NO_ENVIADO'}\n"
        f"Rojas para Trader:\n" + ("\n".join(lineas_r) if lineas_r else "  • Sin asignaciones") + "\n"
        f"Verdes para Trader:\n" + ("\n".join(lineas_v) if lineas_v else "  • Sin asignaciones")
    )


def construir_estado_trader_ia(
    estado_previo: dict,
    ordenes_trader: dict,
    mercado: dict,
    paquete_jefe: dict,
    origen_matriz: str,
    origen_preexp: str,
) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    sem_iso = semana_iso_art(ahora_dt)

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
        "stop_perdida_auto_pct": STOP_PERDIDA_AUTO_PCT,
        "blindaje_piso_real_pct": BLINDAJE_PISO_REAL_PCT,
        "max_retroceso_pico_pct": MAX_RETROCESO_PICO_PCT,
        "techo_cambio_24h_entrada_pct": TECHO_CAMBIO_24H_ENTRADA_PCT,
        "rsi_5m_minimo_impulso": RSI_5M_MINIMO_IMPULSO,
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
    aprendizaje.setdefault("pnl_sprint_actual_usd", 0.0)
    aprendizaje.setdefault("fallos_asistente_jefe", 0)
    aprendizaje.setdefault("fallos_trader_ejecucion", 0)
    aprendizaje.setdefault("deuda_recuperacion_trader", {
        "TRADER_ROJO_1": 0.0,
        "TRADER_ROJO_2": 0.0,
        "TRADER_ROJO_3": 0.0,
    })
    aprendizaje.setdefault("aprendizaje_pase_asistente_jefe", {})
    aprendizaje.setdefault("aprendizaje_por_moneda", {})
    aprendizaje.setdefault("historial_cierres", [])
    aprendizaje.setdefault("observacion_post_cierre", [])
    aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])
    aprendizaje.setdefault("historial_mejoras_sistema", [
        {
            "ts_art": ts_art,
            "version": VERSION_BOT,
            "mejora_aplicada": (
                "Cadena Asistente+Jefe -> Trader cerrada: solo monedas pre-gatillo y/o comprimidas "
                "desde Matriz Central y Bot Pre-Explosión; Trader listo para entrada/salida y Binance solo espejo."
            ),
            "reglas_activas": json.dumps({
                "exigir_pregatillo_o_comprimida": EXIGIR_PREGATILLO_O_COMPRIMIDA,
                "binance_solo_espejo": True,
                "corte_maximo_perdida_pct": STOP_PERDIDA_AUTO_PCT,
                "blindaje_breakeven_pct": BLINDAJE_PISO_REAL_PCT,
                "salidas_escalonadas": "40/30/30",
            }, ensure_ascii=False),
        }
    ])

    verdes_cand = ordenes_trader.get("verdes") or []
    rojas_cand = ordenes_trader.get("rojas") or []

    radar_10 = [
        {
            "rank_cazador": idx,
            "ticker": c["ticker"],
            "symbol": c["symbol"],
            "estado_seguimiento": c["condicion_jefe"],
            "aprobada_jefe": True,
            "horizonte": c["horizonte"],
            "precio_actual": c["precio_actual"],
            "stop_loss": c["stop_loss"],
            "tp1": c["tp1"],
            "tp2": c["tp2"],
            "var_24h": c["var_24h"],
            "vol_usdt": c["vol_usdt"],
            "blindaje": c["score"],
        }
        for idx, c in enumerate(verdes_cand[:10], 1)
    ]

    traders_verdes = []
    for i in range(TRADERS_POR_GRUPO):
        idx_t = i + 1
        c = verdes_cand[i] if i < len(verdes_cand) else None
        sig_rel = verdes_cand[i + TRADERS_POR_GRUPO] if (i + TRADERS_POR_GRUPO) < len(verdes_cand) else None
        if c:
            traders_verdes.append({
                "trader": f"TRADER_VERDE_{idx_t}",
                "estado": f"LISTA_ENTRADA_SALIDA ({c['condicion_jefe']})",
                "ticker": c["ticker"],
                "symbol": c["symbol"],
                "horizonte": c["horizonte"],
                "precio_entrada": c["precio_entrada"],
                "precio_actual": c["precio_actual"],
                "pnl_vivo_usd": 0.0,
                "stop_loss": c["stop_loss"],
                "tp1": c["tp1"],
                "tp2": c["tp2"],
                "var_24h": c["var_24h"],
                "plan_salida": c["plan_salida_trader"],
                "siguiente_relevo": f"{sig_rel['ticker']} @ ${sig_rel['precio_actual']}" if sig_rel else "Esperando relevo Jefe",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
            })
        else:
            traders_verdes.append({
                "trader": f"TRADER_VERDE_{idx_t}",
                "estado": "ESPERANDO_PREGATILLO_COMPRIMIDA_VERDE",
                "ticker": "—",
                "symbol": "—",
                "precio_entrada": 0.0,
                "precio_actual": 0.0,
                "pnl_vivo_usd": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "var_24h": 0.0,
                "plan_salida": "Esperando señal verde desde Asistente + Jefe",
                "siguiente_relevo": "Esperando relevo Jefe",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
            })

    segunda_en_mira = []
    for c in rojas_cand[:3]:
        segunda_en_mira.append({
            "ticker": c["ticker"],
            "symbol": c["symbol"],
            "fase": c["fase"],
            "score": c["score"],
            "alineacion_5m": c["alineacion_5m"],
            "bb_1h": c["bb_1h"],
            "en_pre_gatillo": c["en_pre_gatillo"],
            "es_comprimida": c["es_comprimida"],
            "precio_entrada": c["precio_entrada"],
            "precio_actual": c["precio_actual"],
            "spread_pct": c["spread_pct"],
            "var_24h": c["var_24h"],
            "vol_usdt": c["vol_usdt"],
            "momento_entrada_ok": True,
            "motivo_momento_entrada": c["condicion_jefe"],
            "criterio_decision": c["origen_senal"],
        })

    deudas = aprendizaje.get("deuda_recuperacion_trader") or {}
    deuda_total = round(sum(a_float(v, 0.0) for v in deudas.values()), 2)

    traders_rojos = []
    for i in range(TRADERS_POR_GRUPO):
        nombre_tr = f"TRADER_ROJO_{i + 1}"
        cand_asig = rojas_cand[i] if i < len(rojas_cand) else None
        sig_asig = rojas_cand[i + 1] if (i + 1) < len(rojas_cand) else None
        deuda_tr = a_float(deudas.get(nombre_tr), 0.0)
        if cand_asig:
            relevo_txt = f"{sig_asig['ticker']} @ ${sig_asig['precio_actual']}" if sig_asig else "Esperando relevo Jefe"
            if deuda_tr > 0 and sig_asig:
                relevo_txt = f"{sig_asig['ticker']} @ ${sig_asig['precio_actual']} [Rec +{deuda_tr:.2f}$] (Paso +1)"
            traders_rojos.append({
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": f"LISTA_ENTRADA_SALIDA ({cand_asig['condicion_jefe']})",
                "ticker": cand_asig["ticker"],
                "symbol": cand_asig["symbol"],
                "pct_vivo": "100%",
                "fase": cand_asig["fase"],
                "score": cand_asig["score"],
                "alineacion_5m": cand_asig["alineacion_5m"],
                "bb_1h": cand_asig["bb_1h"],
                "lectura_tecnica_5m": f"PreGatillo={cand_asig['en_pre_gatillo']} | Comprimida={cand_asig['es_comprimida']} | BB1H={cand_asig['bb_1h']}",
                "criterio_decision": cand_asig["origen_senal"],
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": cand_asig["precio_entrada"],
                "pico_subida": cand_asig["precio_actual"],
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "precio_actual": cand_asig["precio_actual"],
                "stop_loss": cand_asig["stop_loss"],
                "pnl_vivo_usd": 0.0,
                "atribucion": "EN_REGLA",
                "tp1": cand_asig["tp1"],
                "tp2": cand_asig["tp2"],
                "siguiente_relevo": relevo_txt,
                "plan_escalonado": cand_asig["plan_salida_trader"],
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
                "var_24h": cand_asig["var_24h"],
            })
        else:
            traders_rojos.append({
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": "ESPERANDO_PREGATILLO_COMPRIMIDA_ROJA",
                "ticker": "—",
                "symbol": "—",
                "pct_vivo": "0%",
                "fase": "ROJO",
                "score": 0.0,
                "alineacion_5m": "—",
                "bb_1h": "—",
                "lectura_tecnica_5m": "Esperando moneda pre-gatillo o comprimida desde Asistente + Jefe",
                "criterio_decision": "Sin moneda aprobada en este ciclo",
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": 0.0,
                "pico_subida": 0.0,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "precio_actual": 0.0,
                "stop_loss": 0.0,
                "pnl_vivo_usd": 0.0,
                "atribucion": "EN_REGLA",
                "tp1": 0.0,
                "tp2": 0.0,
                "siguiente_relevo": "Esperando relevo Jefe",
                "plan_escalonado": "Sin asignación activa",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
                "var_24h": 0.0,
            })

    mesa_verdes = [
        {
            "rank": idx,
            "ticker": c["ticker"],
            "horizonte": c["horizonte"],
            "aprobada_jefe": True,
            "motivo_jefe": f"{c['condicion_jefe']} • {c['origen_senal']}",
            "precio_ref": c["precio_actual"],
            "sl": c["stop_loss"],
            "tp1": c["tp1"],
            "var_24h": c["var_24h"],
            "blindaje": c["score"],
        }
        for idx, c in enumerate(verdes_cand[:10], 1)
    ]
    mesa_rojas = [
        {
            "rank": idx,
            "ticker": c["ticker"],
            "rama": "ROJO_JEFE",
            "fase": c["fase"],
            "score": c["score"],
            "alineacion_5m": c["alineacion_5m"],
            "bb_1h": c["bb_1h"],
            "en_pre_gatillo": c["en_pre_gatillo"],
            "aprobada_jefe": True,
            "motivo_jefe": f"{c['condicion_jefe']} • {c['origen_senal']} (Ent ${c['precio_entrada']} -> TP1 ${c['tp1']} / SL ${c['stop_loss']})",
            "precio_ref": c["precio_actual"],
            "var_24h": c["var_24h"],
        }
        for idx, c in enumerate(rojas_cand[:10], 1)
    ]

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
        f"Asistente+Jefe entregó {len(habilitados)} monedas pre-gatillo/comprimidas ({', '.join(habilitados) if habilitados else 'ninguna'}) "
        f"con entrada, stop y salida escalonada listas para el Trader."
    )

    return {
        "bot": "TRADER IA AUTÓNOMO BETA",
        "mercado": "BINANCE_SPOT",
        "version": VERSION_BOT,
        "actualizado_art": ts_art,
        "semana": sem_iso,
        "operacion_continua_sin_parar_en_meta": OPERACION_CONTINUA_SIN_PARAR_EN_META,
        "poll_vivo_segundos": POLL_VIVO_SEGUNDOS,
        "intervalo_reporte_min": INTERVALO_REPORTE_MIN,
        "intervalo_excel_min": INTERVALO_EXCEL_MIN,
        "stop_perdida_auto_pct": STOP_PERDIDA_AUTO_PCT,
        "blindaje_piso_real_pct": BLINDAJE_PISO_REAL_PCT,
        "max_retroceso_pico_pct": MAX_RETROCESO_PICO_PCT,
        "techo_cambio_24h_entrada_pct": TECHO_CAMBIO_24H_ENTRADA_PCT,
        "modo_rapido_2m": MODO_RAPIDO_2M,
        "duracion_rapida_segundos": DURACION_RAPIDA_SEGUNDOS,
        "paquete_asistente_jefe": {
            "origen_matriz": origen_matriz,
            "origen_preexp": origen_preexp,
            "habilitados": habilitados,
            "descartadas": paquete_jefe.get("descartadas_sin_pregatillo_ni_compresion") or [],
        },
        "fuentes_vivo": {
            "modo": "CADENA_ASISTENTE_JEFE_TRADER_ESPEJO",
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
            "stop_perdida_auto_pct": STOP_PERDIDA_AUTO_PCT,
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
            "rol_trader": f"{VERSION_BOT} • Cadena Asistente+Jefe -> Trader",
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

    # 1. Asistente + Jefe recopila y filtra solo pre-gatillo y/o comprimidas
    paquete_jefe = recopilar_asistente_jefe(datos_matriz, datos_preexp)
    habilitados = paquete_jefe.get("habilitados") or []

    # 2. Espejo de precio en Binance solo para las monedas aprobadas por Asistente + Jefe
    mercado = consultar_precios_espejo_binance(session, habilitados)

    # 3. Trader recibe la información armada para entrada y salida
    ordenes_trader = preparar_ordenes_trader(paquete_jefe, mercado.get("mapa") or {})

    estado_nuevo = construir_estado_trader_ia(
        estado_previo=estado_previo,
        ordenes_trader=ordenes_trader,
        mercado=mercado,
        paquete_jefe=paquete_jefe,
        origen_matriz=origen_matriz,
        origen_preexp=origen_preexp,
    )
    escribir_json_atomico(ARCHIVO_SALIDA_TRADER, estado_nuevo)

    detalle_accion = (
        f"Asistente+Jefe filtró {len(habilitados)} monedas (pre-gatillo/comprimidas); "
        f"Trader listo con {len(ordenes_trader.get('rojas') or [])} rojas y {len(ordenes_trader.get('verdes') or [])} verdes; "
        f"guardó JSON, TXT, CSV y XLSX (8 hojas)."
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
    session.headers.update({"User-Agent": f"TraderIACadena/{VERSION_BOT}"})

    ciclo = 0
    ultimo_estado = None
    ultimo_detalle = ""
    ultimo_tg = False
    ultimo_reg = {}
    print(
        f"🟢 Iniciando {VERSION_BOT} (poll={POLL_VIVO_SEGUNDOS}s | continuo={modo_continuo} | "
        f"rapida_2m={duracion_max_s if duracion_max_s > 0 else 'OFF'}s | excel={ARCHIVO_EXCEL_REGISTRO})"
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
