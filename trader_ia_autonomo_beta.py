#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA • BINANCE SPOT (ARCHIVO ÚNICO UNIFICADO)
Versión: BETA-6.8-UNIFICADO-ASISTENTE-JEFE-TRADER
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
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

TZ_ART = timezone(timedelta(hours=-3))
VERSION_BOT = "BETA-6.8-UNIFICADO-ASISTENTE-JEFE-TRADER"

ARCHIVO_SALIDA_TRADER = (
    os.getenv("ARCHIVO_SALIDA_TRADER") or "estado_trader_ia_autonomo.json"
).strip()

ARCHIVO_REPORTE_TXT = (
    os.getenv("ARCHIVO_REPORTE_TXT") or "reporte_trader_ia_autonomo.txt"
).strip()

ARCHIVO_EXCEL_REGISTRO = (
    os.getenv("ARCHIVO_EXCEL_REGISTRO") or "registro_trader_ia_autonomo.xlsx"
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

BINANCE_BASE_URLS = [
    "https://api.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://data-api.binance.vision",
]

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or "").strip()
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

# Ejecución rápida de 2m (120s) activa por defecto; acepta también DURACION_SESION_MIN si viene definida
MODO_RAPIDO_2M = (os.getenv("MODO_RAPIDO_2M") or "1").strip().lower() in {"1", "true", "yes", "si"}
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
ASIGNACION_USD_DEFAULT = round(CAPITAL_BASE_USD / (TRADERS_POR_GRUPO * 2), 2)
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


def cargar_fuente_opcional(fuentes: list, session: requests.Session) -> tuple:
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
    return {}, ""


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

    carpeta_xlsx = os.path.dirname(os.path.abspath(ARCHIVO_EXCEL_REGISTRO))
    if carpeta_xlsx and not os.path.exists(carpeta_xlsx):
        os.makedirs(carpeta_xlsx, exist_ok=True)

    if os.path.isfile(ARCHIVO_EXCEL_REGISTRO):
        try:
            wb = load_workbook(ARCHIVO_EXCEL_REGISTRO)
        except Exception:
            wb = Workbook()
    else:
        wb = Workbook()

    headers_bitacora = [
        "Fecha ART", "Ciclo", "Versión", "Estado Mercado",
        "Rojas Asignadas", "Verdes Asignadas", "Detalle Rojas",
        "Detalle Verdes", "Telegram", "Qué Hizo el Bot"
    ]
    if "Bitacora_Ciclos" in wb.sheetnames:
        ws_bit = wb["Bitacora_Ciclos"]
    else:
        ws_bit = wb.active
        ws_bit.title = "Bitacora_Ciclos"
        ws_bit.append(headers_bitacora)

    if ws_bit.max_row == 1 and ws_bit.cell(1, 1).value is None:
        ws_bit.append(headers_bitacora)

    ws_bit.append(fila_bitacora)

    if "Snapshot_Traders" in wb.sheetnames:
        ws_snap = wb["Snapshot_Traders"]
        ws_snap.delete_rows(1, ws_snap.max_row + 1)
    else:
        ws_snap = wb.create_sheet("Snapshot_Traders")

    ws_snap.append([
        "Actualizado ART", "Grupo", "Trader", "Ticker", "Estado",
        "Precio Actual", "Var 24h %", "Stop Loss", "TP1", "Siguiente Relevo", "Asignación USD"
    ])
    for t in rojas:
        ws_snap.append([
            ahora_str, "ROJO", t.get("trader"), t.get("ticker"), t.get("estado"),
            a_float(t.get("precio_actual")), a_float(t.get("var_24h")),
            a_float(t.get("stop_loss")), a_float(t.get("tp1")),
            t.get("siguiente_relevo"), a_float(t.get("asignacion_usd"))
        ])
    for t in verdes:
        ws_snap.append([
            ahora_str, "VERDE", t.get("trader"), t.get("ticker"), t.get("estado"),
            a_float(t.get("precio_actual")), a_float(t.get("var_24h")),
            a_float(t.get("stop_loss")), a_float(t.get("tp1")),
            t.get("siguiente_relevo"), a_float(t.get("asignacion_usd"))
        ])

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for ws in (ws_bit, ws_snap):
        for col_idx in range(1, ws.max_column + 1):
            c = ws.cell(1, col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center")
        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 12), 48)

    tmp_xlsx = f"{ARCHIVO_EXCEL_REGISTRO}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    wb.save(tmp_xlsx)
    os.replace(tmp_xlsx, ARCHIVO_EXCEL_REGISTRO)

    return {
        "excel": ARCHIVO_EXCEL_REGISTRO,
        "csv": ARCHIVO_CSV_BITACORA,
        "fila_excel": ws_bit.max_row,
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


def obtener_mercado_vivo_binance(session: requests.Session) -> dict:
    tickers = []
    for base in BINANCE_BASE_URLS:
        try:
            r = session.get(f"{base}/api/v3/ticker/24hr", timeout=10)
            if r.status_code == 200:
                arr = r.json()
                if isinstance(arr, list) and arr:
                    tickers = arr
                    break
        except Exception:
            continue

    mapa = {}
    ganadoras = []
    for t in tickers:
        if not isinstance(t, dict):
            continue
        sym = str(t.get("symbol") or "")
        if not sym.endswith("USDT"):
            continue
        tk = normalizar_ticker(sym)
        if not tk:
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
            "symbol": sym,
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


def construir_candidatas_integradas(
    mapa_mercado: dict,
    datos_matriz: dict,
    datos_preexp: dict,
) -> dict:
    externas_rojas = {}
    externas_verdes = {}

    if isinstance(datos_matriz, dict) and datos_matriz:
        for it in (
            (datos_matriz.get("etapa_4_mesa_trader_rojas") or {}).get("ordenes_listas_p1_p2")
            or (datos_matriz.get("etapa_4_mesa_trader_rojas") or {}).get("top_10_priorizadas")
            or []
        ):
            if isinstance(it, dict):
                tk = normalizar_ticker(it.get("ticker") or it.get("symbol"))
                if tk:
                    externas_rojas[tk] = it
        for it in (datos_matriz.get("etapa_3_mesa_trader_verdes") or []):
            if isinstance(it, dict):
                tk = normalizar_ticker(it.get("ticker") or it.get("symbol"))
                if tk:
                    externas_verdes[tk] = it

    if isinstance(datos_preexp, dict) and datos_preexp:
        for it in (
            datos_preexp.get("top_10_potencial")
            or datos_preexp.get("candidatas_pre_explosion")
            or []
        ):
            if isinstance(it, dict):
                tk = normalizar_ticker(it.get("ticker") or it.get("symbol"))
                if tk and tk not in externas_rojas:
                    externas_rojas[tk] = it

    candidatas_verdes = []
    candidatas_rojas = []

    for tk, m in mapa_mercado.items():
        precio = m["precio"]
        pct_24h = m["cambio_24h"]
        vol = m["vol_usdt"]
        spread = m["spread_pct"]
        pos_rango = m["pos_rango_24h"]

        if vol < 250_000.0 or spread > 1.2:
            continue

        p_ent = precio
        sl = round(p_ent * (1.0 - STOP_PERDIDA_AUTO_PCT / 100.0), 8)
        tp1 = round(p_ent * 1.10, 8)
        tp2 = round(p_ent * 1.18, 8)

        if -1.5 <= pct_24h <= TECHO_CAMBIO_24H_ENTRADA_PCT and 0.35 <= pos_rango <= 0.92:
            ext_r = externas_rojas.get(tk) or {}
            score_r = a_float(ext_r.get("score"), 0.0)
            if score_r <= 0:
                score_r = round(
                    min(99.0, 65.0 + max(0.0, pct_24h) * 2.2 + pos_rango * 18.0 - spread * 8.0),
                    2,
                )
            en_pre = bool(ext_r.get("en_pre_gatillo", pos_rango >= 0.55 and pct_24h >= 0.8))
            bb_1h = str(ext_r.get("bb_1h") or ("Pre-Explosión" if en_pre else "Compresión"))
            alin_5m = str(ext_r.get("alineacion_5m") or ("3/4" if en_pre else "2/4"))
            candidatas_rojas.append({
                "ticker": tk,
                "symbol": m["symbol"],
                "fase": "ROJO",
                "score": score_r,
                "alineacion_5m": alin_5m,
                "bb_1h": bb_1h,
                "en_pre_gatillo": en_pre,
                "precio_entrada": round(p_ent, 8),
                "precio_actual": round(precio, 8),
                "stop_loss": sl,
                "tp1": tp1,
                "tp2": tp2,
                "spread_pct": spread,
                "var_24h": pct_24h,
                "vol_usdt": vol,
                "horizonte": "Intradía / Relevo rápido",
                "origen_senal": "UNIFICADO_MATRIZ_PREEXPLOSION_ROJO",
            })

        if 1.5 <= pct_24h <= 16.0 and pos_rango >= 0.45:
            ext_v = externas_verdes.get(tk) or {}
            score_v = a_float(ext_v.get("score"), 0.0)
            if score_v <= 0:
                score_v = round(
                    min(99.5, 68.0 + pct_24h * 1.8 + pos_rango * 15.0 - spread * 6.0),
                    2,
                )
            candidatas_verdes.append({
                "ticker": tk,
                "symbol": m["symbol"],
                "fase": "VERDE",
                "score": score_v,
                "alineacion_5m": str(ext_v.get("alineacion_5m") or "4/4"),
                "bb_1h": str(ext_v.get("bb_1h") or "Expansión Activa"),
                "en_pre_gatillo": False,
                "precio_entrada": round(p_ent, 8),
                "precio_actual": round(precio, 8),
                "stop_loss": sl,
                "tp1": tp1,
                "tp2": tp2,
                "spread_pct": spread,
                "var_24h": pct_24h,
                "vol_usdt": vol,
                "horizonte": "Zona Dorada / 2-5 días",
                "origen_senal": "UNIFICADO_MATRIZ_PREEXPLOSION_VERDE",
            })

    candidatas_rojas.sort(key=lambda x: (-x["score"], -x["vol_usdt"]))
    candidatas_verdes.sort(key=lambda x: (-x["score"], -x["vol_usdt"]))
    return {"rojas": candidatas_rojas[:12], "verdes": candidatas_verdes[:12]}


def evaluar_momento_entrada_asistente_jefe_trader(
    cand: dict,
    estado_aprendizaje: dict,
    es_carril_rojo: bool,
) -> tuple:
    tk = cand["ticker"]
    penalizaciones_moneda = (estado_aprendizaje.get("aprendizaje_por_moneda") or {}).get(tk) or {}
    cortes_prev = int(a_float(penalizaciones_moneda.get("cortes_contra"), 0))
    if cortes_prev >= MAX_CORTES_VETO_MONEDA or "VETADA" in str(
        penalizaciones_moneda.get("regla_aprendida") or ""
    ).upper():
        return False, f"VETADA_POR_CORTES ({cortes_prev}/{MAX_CORTES_VETO_MONEDA})"

    precio = a_float(cand.get("precio_actual"), 0.0)
    if precio <= 0:
        return False, "SIN_PRECIO_VIVO"

    spread = a_float(cand.get("spread_pct"), 0.0)
    if spread > 1.2:
        return False, f"SPREAD_ALTO ({spread:.3f}%)"

    var_24h = a_float(cand.get("var_24h"), 0.0)
    if es_carril_rojo and var_24h > TECHO_CAMBIO_24H_ENTRADA_PCT:
        return False, f"FUERA_TECHO_24H ({var_24h:+.2f}% > {TECHO_CAMBIO_24H_ENTRADA_PCT}%)"

    if es_carril_rojo and not bool(cand.get("en_pre_gatillo", False)) and var_24h < 0.5:
        return False, "ESPERANDO_CONFIRMACION_PRE_GATILLO"

    return True, "MOMENTO_ENTRADA_APROBADO_JEFE"


def formatear_resumen_operativo(
    est: dict,
    ciclo: int,
    detalle_accion: str = "",
    tg_ok: bool = False,
) -> str:
    rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    verdes = (est.get("vineta_1_grupo_trader_verde") or {}).get("traders") or []
    lineas_r = [
        f"  • {t.get('trader')}: {t.get('ticker')} ({t.get('estado')}) | 24h={a_float(t.get('var_24h')):+.2f}% | Rel={t.get('siguiente_relevo')}"
        for t in rojas
    ]
    lineas_v = [
        f"  • {t.get('trader')}: {t.get('ticker')} ({t.get('estado')}) | 24h={a_float(t.get('var_24h')):+.2f}% | Rel={t.get('siguiente_relevo')}"
        for t in verdes
    ]
    destino_tg = f"{TELEGRAM_CHAT_ID} (topic {TELEGRAM_TOPIC_ID})" if TELEGRAM_TOPIC_ID else TELEGRAM_CHAT_ID
    return (
        f"TRADER IA AUTÓNOMO [{est.get('version')}] • {est.get('actualizado_art')} • Ciclo #{ciclo}\n"
        f"Acción: {detalle_accion or 'Ciclo de escaneo y registro'}\n"
        f"Binance Live: {((est.get('fuentes_vivo') or {}).get('binance_live_ok'))} | "
        f"Excel: {ARCHIVO_EXCEL_REGISTRO} | Telegram ({destino_tg}): {'OK' if tg_ok else 'NO_ENVIADO'}\n"
        f"Rojas:\n" + ("\n".join(lineas_r) if lineas_r else "  • Sin asignaciones") + "\n"
        f"Verdes:\n" + ("\n".join(lineas_v) if lineas_v else "  • Sin asignaciones")
    )


def construir_estado_trader_ia(
    estado_previo: dict,
    senales: dict,
    mercado: dict,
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
    aprendizaje.setdefault("pnl_sprint_actual_usd", 0.0)
    aprendizaje.setdefault("deuda_recuperacion_trader", {
        "TRADER_ROJO_1": 0.0,
        "TRADER_ROJO_2": 0.0,
        "TRADER_ROJO_3": 0.0,
    })
    aprendizaje.setdefault("aprendizaje_pase_asistente_jefe", {})
    aprendizaje.setdefault("aprendizaje_por_moneda", {})
    aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])

    verdes_cand = senales.get("verdes") or []
    rojas_cand = senales.get("rojas") or []

    radar_10 = [
        {
            "rank_cazador": idx,
            "ticker": c["ticker"],
            "symbol": c["symbol"],
            "estado_seguimiento": c["origen_senal"],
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
            hab_v, motivo_v = evaluar_momento_entrada_asistente_jefe_trader(c, aprendizaje, False)
            traders_verdes.append({
                "trader": f"TRADER_VERDE_{idx_t}",
                "estado": "OPERANDO_ALZA_EN_VIVO" if hab_v else motivo_v,
                "ticker": c["ticker"],
                "symbol": c["symbol"],
                "horizonte": c["horizonte"],
                "precio_entrada": c["precio_entrada"],
                "precio_actual": c["precio_actual"],
                "stop_loss": c["stop_loss"],
                "tp1": c["tp1"],
                "tp2": c["tp2"],
                "var_24h": c["var_24h"],
                "plan_salida": f"Salidas escalonadas 40/30/30 + corte -{MAX_RETROCESO_PICO_PCT:.2f}% pico -> TP1 ${c['tp1']}",
                "siguiente_relevo": f"{sig_rel['ticker']} @ ${sig_rel['precio_actual']}" if sig_rel else "Vigilando Matriz / Pre-Explosión",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
            })
        else:
            traders_verdes.append({
                "trader": f"TRADER_VERDE_{idx_t}",
                "estado": "ESPERANDO_SENAL_MATRIZ_VERDE",
                "ticker": "—",
                "symbol": "—",
                "precio_entrada": 0.0,
                "precio_actual": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "var_24h": 0.0,
                "siguiente_relevo": "Vigilando Matriz / Pre-Explosión",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
            })

    segunda_en_mira = []
    for c in rojas_cand[:3]:
        hab, motivo_hab = evaluar_momento_entrada_asistente_jefe_trader(c, aprendizaje, True)
        segunda_en_mira.append({
            "ticker": c["ticker"],
            "symbol": c["symbol"],
            "fase": c["fase"],
            "score": c["score"],
            "alineacion_5m": c["alineacion_5m"],
            "bb_1h": c["bb_1h"],
            "en_pre_gatillo": c["en_pre_gatillo"],
            "precio_entrada": c["precio_entrada"],
            "precio_actual": c["precio_actual"],
            "spread_pct": c["spread_pct"],
            "var_24h": c["var_24h"],
            "vol_usdt": c["vol_usdt"],
            "momento_entrada_ok": hab,
            "motivo_momento_entrada": motivo_hab,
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
            hab, motivo_hab = evaluar_momento_entrada_asistente_jefe_trader(cand_asig, aprendizaje, True)
            traders_rojos.append({
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": "LISTA_MOMENTO_ENTRADA" if hab else motivo_hab,
                "ticker": cand_asig["ticker"],
                "symbol": cand_asig["symbol"],
                "fase": cand_asig["fase"],
                "score": cand_asig["score"],
                "alineacion_5m": cand_asig["alineacion_5m"],
                "bb_1h": cand_asig["bb_1h"],
                "lectura_tecnica_5m": f"Pre-Explosión={cand_asig['en_pre_gatillo']} | BB1H={cand_asig['bb_1h']} | 5m={cand_asig['alineacion_5m']}",
                "criterio_decision": f"{cand_asig['origen_senal']} ({motivo_hab})",
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": cand_asig["precio_entrada"],
                "precio_actual": cand_asig["precio_actual"],
                "stop_loss": cand_asig["stop_loss"],
                "tp1": cand_asig["tp1"],
                "tp2": cand_asig["tp2"],
                "siguiente_relevo": f"{sig_asig['ticker']} @ ${sig_asig['precio_actual']}" if sig_asig else "Vigilando Pre-Explosión / Matriz",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
                "var_24h": cand_asig["var_24h"],
            })
        else:
            traders_rojos.append({
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": "BUSCANDO_CANDIDATA_LISTA_MATRIZ",
                "ticker": "—",
                "symbol": "—",
                "fase": "ROJO",
                "score": 0.0,
                "alineacion_5m": "—",
                "bb_1h": "—",
                "lectura_tecnica_5m": "Escaneando en vivo Matriz Central y Pre-Explosión",
                "criterio_decision": "Esperando candidata habilitada por momento de entrada",
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": 0.0,
                "precio_actual": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "siguiente_relevo": "Vigilando Pre-Explosión / Matriz",
                "asignacion_usd": ASIGNACION_USD_DEFAULT,
                "var_24h": 0.0,
            })

    mesa_verdes = [
        {
            "rank": idx,
            "ticker": c["ticker"],
            "horizonte": c["horizonte"],
            "aprobada_jefe": True,
            "motivo_jefe": c["origen_senal"],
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
            "fase": c["fase"],
            "score": c["score"],
            "alineacion_5m": c["alineacion_5m"],
            "bb_1h": c["bb_1h"],
            "en_pre_gatillo": c["en_pre_gatillo"],
            "aprobada_jefe": True,
            "motivo_jefe": c["origen_senal"],
            "precio_ref": c["precio_actual"],
            "var_24h": c["var_24h"],
        }
        for idx, c in enumerate(rojas_cand[:10], 1)
    ]

    pnl_cerrado = a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0)
    faltante_meta = round(max(0.0, META_SEMANAL_USD - pnl_cerrado + deuda_total), 2)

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
        "fuentes_vivo": {
            "modo": "ARCHIVO_UNICO_INTEGRADO_LIVE",
            "override_matriz_central": origen_matriz or "CALCULADO_EN_VIVO_INTERNO",
            "override_pre_explosion": origen_preexp or "CALCULADO_EN_VIVO_INTERNO",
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
                "deuda_recuperacion_activa_usd": deuda_total,
                "faltante_para_meta_usd": faltante_meta,
                "meta_alcanzada": pnl_cerrado >= META_SEMANAL_USD,
                "sigue_operando_tras_meta": OPERACION_CONTINUA_SIN_PARAR_EN_META,
            },
        },
        "vineta_5_ejecucion_pre_gatillo_y_ganancias": {
            "rol_trader": f"{VERSION_BOT} • Unificado en vivo",
            "operaciones_rojas": traders_rojos,
            "operaciones_verdes": traders_verdes,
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

    datos_matriz, origen_matriz = cargar_fuente_opcional(MATRIZ_CENTRAL_FUENTES, session)
    datos_preexp, origen_preexp = cargar_fuente_opcional(PRE_EXPLOSION_FUENTES, session)
    mercado = obtener_mercado_vivo_binance(session)
    n_pares = len(mercado.get("mapa") or {})
    senales = construir_candidatas_integradas(
        mapa_mercado=mercado.get("mapa") or {},
        datos_matriz=datos_matriz,
        datos_preexp=datos_preexp,
    )

    estado_nuevo = construir_estado_trader_ia(
        estado_previo=estado_previo,
        senales=senales,
        mercado=mercado,
        origen_matriz=origen_matriz,
        origen_preexp=origen_preexp,
    )
    escribir_json_atomico(ARCHIVO_SALIDA_TRADER, estado_nuevo)

    detalle_accion = (
        f"Leyó {n_pares} pares en Binance; seleccionó {len(senales.get('rojas') or [])} rojas y "
        f"{len(senales.get('verdes') or [])} verdes; guardó JSON, TXT, CSV y XLSX."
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
    session.headers.update({"User-Agent": f"TraderIAUnificado/{VERSION_BOT}"})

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
