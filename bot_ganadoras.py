#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT MONEDAS GANADORAS V6.8 (PASO 1 SINCRONIZADO: TRAZABILIDAD HISTÓRICA REAL + EXCL_BASE UNIFICADO)
- Modo Espejo Real con Binance Spot 24h usando EXCL_BASE ampliado (sin bStocks ni tokens sintéticos)
- CRUCE_Y_PATRONES lee historial_ganadoras.json, reporte_ia_pre_explosion.json (incluyendo autopsia_ganadoras),
  6_TRAZABILIDAD_Y_PATRONES / 12_AUTOPSIA_GANADORAS de Pre-Explosión y 4_RANKING_MONEDAS / 7_SEGUIMIENTO_GRADUADAS_30D
  de Cazador para reflejar la fecha histórica real más antigua de 1ª detección y ruta de colores (🟢 -> 🔴)
- Recalcula automáticamente fecha_verde y dias_demora si detecta una fecha histórica previa más antigua
- Cierre automático como ACIERTO al superar +15.0% en 24h o entrar al Top Ganadoras
- Refresco de precios y % en vivo justo antes de enviar el reporte a Telegram y generar/enviar el Excel
"""

import os
import re
import sys
import json
import time
import glob
import random
import html
import subprocess
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta

for mod, pkg in [
    ("requests", "requests"),
    ("matplotlib", "matplotlib"),
    ("openpyxl", "openpyxl"),
    ("google.genai", "google-genai")
]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
from requests.adapters import HTTPAdapter
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from google import genai

TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (
    os.getenv("TOPIC_ID_GANADORAS")
    or os.getenv("TELEGRAM_MESSAGE_THREAD_ID")
    or os.getenv("TOPIC_ID_CENTRAL")
    or ""
).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()
BASE_URL_NETLIFY = "https://gregarious-frangollo-0346c5.netlify.app"

HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
HISTORIAL_PERLAS_FILE = "historial_perlas.json"
REPORTE_PRE_EXPLOSION_FILE = "reporte_ia_pre_explosion.json"
DATOS_PRE_EXPLOSION_FILE = "datos_pre_explosion_ia.json"
EXCEL_CAZADOR_FILE = "HISTORICO_CAZADOR_TACTICO.xlsx"
EXCEL_AUDITORIA_FILE = "AUDITORIA_VERDE_GANADORAS.xlsx"
EXCEL_PRE_EXPLOSION_UNIFICADO_FILE = "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v2.xlsx"
EXCEL_PRE_EXPLOSION_FILE = "AUDITORIA_PRE_EXPLOSION.xlsx"
REPORTE_IA_GANADORAS_FILE = "reporte_ia_ganadoras.json"
DIAS_RETENCION = 365
UMBRAL_GANADORA_PCT = 15.0
MODELOS_GEMINI_GANADORAS = ["gemini-2.5-flash", "gemini-2.5-flash-lite"]

MESES_ES = {
    1: "ENERO", 2: "FEBRERO", 3: "MARZO", 4: "ABRIL",
    5: "MAYO", 6: "JUNIO", 7: "JULIO", 8: "AGOSTO",
    9: "SEPTIEMBRE", 10: "OCTUBRE", 11: "NOVIEMBRE", 12: "DICIEMBRE"
}
DIAS_SEMANA_ES = {
    0: "LUNES", 1: "MARTES", 2: "MIERCOLES", 3: "JUEVES",
    4: "VIERNES", 5: "SABADO", 6: "DOMINGO"
}

EXCL_STABLES_FIAT = {
    'USDT', 'USDC', 'FDUSD', 'DAI', 'TUSD', 'USDP', 'EUR', 'GBP', 'AUD', 'BRL', 'ARS', 'TRY', 'BUSD',
    'USD1', 'AEUR', 'EURI', 'USDE', 'RLUSD', 'RWUSD', 'XUSD', 'BFUSD', 'U', 'USDG', 'USDS', 'PYUSD',
    'PAXG', 'XAUT'
}

# Diccionario unificado de exclusión (EXCL_BASE) para trabajar exclusivamente sobre criptomonedas Spot puras
EXCL_BASE = EXCL_STABLES_FIAT | {
    'BNCB', 'SNXXB', 'INTWB', 'TQQQB', 'SOXSB', 'SOXLB', 'MINIMAXB',
    'QNTB', 'MVLLB', 'MRNAB', 'ANTB', 'BOTB', 'USARB',
    'SKDDB', 'CBRSB', 'UVXYB', 'MUUB', 'SHAZB',
    'BAAPL', 'BAMZN', 'BGOOGL', 'BMSFT', 'BTSLA', 'BNVDA', 'BMETA', 'BNFLX',
    'BCOIN', 'BMSTR', 'BHOOD', 'BPLTR', 'BAMD', 'BINTC', 'BUBER', 'BSHOP',
    'BSPY', 'BQQQ', 'BGLD', 'BSLV', 'BIWM', 'BDIA', 'BARKK'
}

BSTOCK_SUBYACENTES = {
    'AAPL', 'AMZN', 'GOOG', 'GOOGL', 'MSFT', 'TSLA', 'NVDA', 'META', 'NFLX',
    'COIN', 'MSTR', 'HOOD', 'PLTR', 'INTC', 'UBER', 'SHOP', 'PYPL', 'DIS', 'BA',
    'AMD', 'SNXX', 'INTW', 'TQQQ', 'SOXS', 'SOXL', 'SKDD', 'QNT', 'MVLL', 'MRNA',
    'ANT', 'BOT', 'USAR', 'CBRS', 'UVXY', 'MUU', 'SHAZ', 'SPY', 'QQQ', 'GLD',
    'SLV', 'IWM', 'DIA', 'ARKK', 'BNC', 'MINIMAX'
}


def ahora_art():
    return datetime.now(TZ_ART)


def limpiar_ticker(raw_val):
    s = str(raw_val or "").upper().strip()
    s = re.sub(r'[^A-Z0-9]', '', s)
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    return s


def es_simbolo_valido(base):
    base = limpiar_ticker(base)
    if not base or base in EXCL_BASE:
        return False
    if not re.match(r'^[A-Z0-9]+$', base):
        return False
    if re.search(r'(UP|DOWN|BULL|BEAR)$', base) and len(base) > 4:
        return False
    if len(base) >= 4 and base.startswith("B") and base[1:] in BSTOCK_SUBYACENTES:
        return False
    if len(base) >= 4 and base.endswith("B") and base[:-1] in BSTOCK_SUBYACENTES:
        return False
    return True


def parsear_fecha_segura(fecha_str):
    if not fecha_str:
        return None
    if isinstance(fecha_str, datetime):
        return fecha_str.date()
    if hasattr(fecha_str, "year") and hasattr(fecha_str, "month") and hasattr(fecha_str, "day"):
        return fecha_str
    if not isinstance(fecha_str, str):
        return None
    txt = fecha_str.strip()
    m_iso = re.search(r'(\d{4}[-/]\d{2}[-/]\d{2})', txt)
    if m_iso:
        cand = m_iso.group(1).replace('/', '-')
        try:
            return datetime.strptime(cand, '%Y-%m-%d').date()
        except Exception:
            pass
    m_lat = re.search(r'(\d{2}/\d{2}/\d{4})', txt)
    if m_lat:
        try:
            return datetime.strptime(m_lat.group(1), '%d/%m/%Y').date()
        except Exception:
            pass
    return None


def formatear_precio(precio):
    if precio is None or precio <= 0:
        return "$0.00"
    if precio >= 100:
        return f"${precio:,.2f}"
    if precio >= 1.0:
        return f"${precio:.4f}"
    if precio >= 0.01:
        return f"${precio:.5f}"
    if precio >= 0.0001:
        return f"${precio:.6f}"
    return f"${precio:.8f}"


def calcular_precio_base_0(precio_actual, cambio_pct, precio_base_guardado=0.0):
    p_base = float(precio_base_guardado or 0.0)
    if p_base > 0:
        return round(p_base, 8)
    p_act = float(precio_actual or 0.0)
    factor = 1.0 + (float(cambio_pct or 0.0) / 100.0)
    if p_act > 0 and factor > 0:
        return round(p_act / factor, 8)
    return p_act


def buscar_archivo_repo(nombre_archivo):
    if os.path.exists(nombre_archivo):
        return nombre_archivo
    encontrados = glob.glob(f"**/{nombre_archivo}", recursive=True)
    return encontrados[0] if encontrados else ""


def cargar_json_dict(nombre_archivo):
    ruta = buscar_archivo_repo(nombre_archivo)
    if not ruta:
        return {}
    try:
        with open(ruta, 'r', encoding='utf-8') as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def cargar_historial_ganadoras():
    base = {
        "ultima_actualizacion": "",
        "dias": {},
        "ultimo_reporte_semanal": "",
        "ultimo_envio_excel": "",
        "registro_verdes": {}
    }
    ruta_hist = buscar_archivo_repo(HISTORIAL_GANADORAS_FILE)
    if ruta_hist:
        try:
            with open(ruta_hist, 'r', encoding='utf-8') as f:
                data = json.load(f)
            if isinstance(data, dict):
                dias_limpios = {}
                hoy = ahora_art().date()
                for f_str, lista in (data.get("dias") or {}).items():
                    f_dt = parsear_fecha_segura(f_str)
                    if f_dt and (hoy - f_dt).days <= DIAS_RETENCION:
                        lista_filtrada = [
                            it for it in (lista or [])
                            if isinstance(it, dict) and es_simbolo_valido(it.get("ticker") or it.get("symbol"))
                        ]
                        dias_limpios[f_dt.strftime('%Y-%m-%d')] = lista_filtrada
                base["dias"] = dias_limpios
                base["ultima_actualizacion"] = data.get("ultima_actualizacion", "")
                base["ultimo_reporte_semanal"] = data.get("ultimo_reporte_semanal", "")
                base["ultimo_envio_excel"] = data.get("ultimo_envio_excel", "")

                reg_raw = data.get("registro_verdes", {})
                reg_limpio = {}
                if isinstance(reg_raw, dict):
                    for sym, info in reg_raw.items():
                        if not isinstance(info, dict):
                            continue
                        base_sym = limpiar_ticker(info.get("ticker") or sym)
                        if not es_simbolo_valido(base_sym):
                            continue
                        f_v = parsear_fecha_segura(info.get("fecha_verde", ""))
                        if f_v:
                            info["ticker"] = base_sym
                            info["symbol"] = f"{base_sym}USDT"
                            info["fecha_verde"] = f_v.strftime('%Y-%m-%d')
                            reg_limpio[f"{base_sym}USDT"] = info
                base["registro_verdes"] = reg_limpio
        except Exception as e:
            print(f"⚠️ Error cargando {HISTORIAL_GANADORAS_FILE}: {e}")
    return base


def guardar_historial_ganadoras(historial):
    try:
        with open(HISTORIAL_GANADORAS_FILE, 'w', encoding='utf-8') as f:
            json.dump(historial, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando {HISTORIAL_GANADORAS_FILE}: {e}")


def crear_sesion_binance():
    session = requests.Session()
    adapter = HTTPAdapter(pool_connections=24, pool_maxsize=24, max_retries=1)
    session.mount("https://", adapter)
    session.headers.update({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json",
        "Cache-Control": "no-cache, no-store, must-revalidate",
        "Pragma": "no-cache"
    })
    return session


def _fetch_klines_1d_simbolo(session, sym, start_ms, end_ms):
    urls = [
        "https://api.binance.com/api/v3/klines",
        "https://data-api.binance.vision/api/v3/klines"
    ]
    params = {
        "symbol": sym,
        "interval": "1d",
        "startTime": start_ms,
        "endTime": end_ms,
        "limit": 40
    }
    for url in urls:
        try:
            r = session.get(url, params=params, timeout=10)
            if r.status_code == 200:
                data = r.json()
                if isinstance(data, list):
                    return sym, data
        except Exception:
            continue
    return sym, []


def completar_historial_mes_binance(session, simbolos_activos, historial):
    hoy_dt = ahora_art().date()
    primer_dia_mes = hoy_dt.replace(day=1)
    ayer_dt = hoy_dt - timedelta(days=1)

    if ayer_dt < primer_dia_mes:
        return False

    dias_dict = historial.setdefault("dias", {})
    fechas_faltantes = []
    cursor = primer_dia_mes
    while cursor <= ayer_dt:
        f_str = cursor.strftime('%Y-%m-%d')
        if f_str not in dias_dict or len(dias_dict.get(f_str, [])) == 0:
            fechas_faltantes.append(f_str)
        cursor += timedelta(days=1)

    if not fechas_faltantes:
        return False

    print(f"🔄 Reconstruyendo {len(fechas_faltantes)} días faltantes del mes (ART) desde Binance: {fechas_faltantes[0]} -> {fechas_faltantes[-1]}")
    inicio_busqueda = primer_dia_mes - timedelta(days=1)
    start_ms = int(datetime(inicio_busqueda.year, inicio_busqueda.month, inicio_busqueda.day, 0, 0, tzinfo=TZ_ART).timestamp() * 1000)
    end_ms = int(datetime(ayer_dt.year, ayer_dt.month, ayer_dt.day, 23, 59, 59, tzinfo=TZ_ART).timestamp() * 1000)

    simbolos_filtrados = [
        s for s in sorted(simbolos_activos)
        if s.endswith("USDT") and es_simbolo_valido(s[:-4])
    ]

    candidatas_por_fecha = {f: [] for f in fechas_faltantes}
    faltantes_set = set(fechas_faltantes)

    with ThreadPoolExecutor(max_workers=12) as executor:
        futuros = {
            executor.submit(_fetch_klines_1d_simbolo, session, sym, start_ms, end_ms): sym
            for sym in simbolos_filtrados
        }
        for fut in as_completed(futuros):
            sym, klines = fut.result()
            base = sym[:-4]
            for k in klines:
                try:
                    close_ts_ms = int(k[6])
                    f_str = datetime.fromtimestamp(close_ts_ms / 1000.0, tz=TZ_ART).strftime('%Y-%m-%d')
                    if f_str not in faltantes_set:
                        continue
                    open_p = float(k[1])
                    high_p = float(k[2])
                    low_p = float(k[3])
                    close_p = float(k[4])
                    quote_vol = float(k[7])
                    if open_p <= 0 or close_p <= 0:
                        continue
                    cambio_pct = ((close_p - open_p) / open_p) * 100.0
                    if quote_vol >= 50_000 and cambio_pct > 0.0:
                        pos_rango = round(((close_p - low_p) / (high_p - low_p)) * 100, 1) if high_p > low_p else 50.0
                        candidatas_por_fecha[f_str].append({
                            "symbol": sym,
                            "ticker": base,
                            "precio_base": round(open_p, 8),
                            "precio": round(close_p, 8),
                            "cambio_24h": round(cambio_pct, 2),
                            "vol_usdt": round(quote_vol, 2),
                            "high": high_p,
                            "low": low_p,
                            "pos_rango": pos_rango
                        })
                except Exception:
                    continue

    dias_agregados = 0
    for f_str in fechas_faltantes:
        lista = candidatas_por_fecha.get(f_str, [])
        lista.sort(key=lambda x: x["cambio_24h"], reverse=True)
        top20 = lista[:20]
        for idx, it in enumerate(top20, start=1):
            it["rank"] = idx
        dias_dict[f_str] = top20
        if top20:
            dias_agregados += 1

    guardar_historial_ganadoras(historial)
    print(f"✅ Backfill completado: {dias_agregados} días cargados con Top Ganadoras en {HISTORIAL_GANADORAS_FILE}.")
    return dias_agregados > 0


def _registrar_en_ref(
    ref, base, f_str, p_val, sem_ini, secuencia="", estructura="",
    prob_rebote=0.0, cerrada_ganadora=False, fecha_cierre="", precio_cierre=0.0,
    subida_cierre_pct=0.0, fecha_es_real=True
):
    base = limpiar_ticker(base)
    if not base or not es_simbolo_valido(base):
        return
    f_dt = parsear_fecha_segura(f_str)
    if not f_dt:
        return
    f_norm = f_dt.strftime('%Y-%m-%d')

    entry = ref.setdefault(base, {
        "primera_fecha": f_norm,
        "fecha_real_confirmada": bool(fecha_es_real),
        "ultima_fecha": f_norm,
        "sem_ini": sem_ini,
        "precio_radar": p_val,
        "precio_radar_reciente": p_val,
        "veces_radar": 0,
        "secuencia": secuencia or sem_ini,
        "estructura": estructura or "Radar E1/E2",
        "prob_rebote": prob_rebote,
        "cerrada_ganadora": False,
        "fecha_cierre": "",
        "precio_cierre": 0.0,
        "subida_cierre_pct": 0.0
    })
    entry["veces_radar"] += 1

    # Priorizar fecha real confirmada y siempre conservar la primera fecha histórica más antigua
    debe_actualizar_primera = False
    if fecha_es_real and not entry.get("fecha_real_confirmada"):
        debe_actualizar_primera = True
    elif fecha_es_real == entry.get("fecha_real_confirmada") and f_norm < entry["primera_fecha"]:
        debe_actualizar_primera = True
    elif not fecha_es_real and not entry.get("fecha_real_confirmada") and f_norm < entry["primera_fecha"]:
        debe_actualizar_primera = True

    if debe_actualizar_primera:
        entry["primera_fecha"] = f_norm
        entry["fecha_real_confirmada"] = bool(fecha_es_real)
        if sem_ini:
            entry["sem_ini"] = sem_ini
        if p_val > 0:
            entry["precio_radar"] = p_val
    elif entry.get("precio_radar", 0.0) <= 0 and p_val > 0:
        entry["precio_radar"] = p_val

    if f_norm >= entry["ultima_fecha"]:
        entry["ultima_fecha"] = f_norm
        if p_val > 0:
            entry["precio_radar_reciente"] = p_val

    sec_s = str(secuencia or "").strip()
    if sec_s and sec_s != "-":
        actual_sec = str(entry.get("secuencia") or "")
        tiene_ruta_nueva = ("->" in sec_s or "➔" in sec_s or "→" in sec_s)
        tiene_ruta_actual = ("->" in actual_sec or "➔" in actual_sec or "→" in actual_sec)
        if (tiene_ruta_nueva and len(sec_s) >= len(actual_sec)) or (not tiene_ruta_actual and actual_sec in ("", "-", "🟢 VERDE", "🟢 CAZADOR_E1")):
            entry["secuencia"] = sec_s

    if estructura and entry.get("estructura") in ("", "-", "Radar E1/E2"):
        entry["estructura"] = estructura
    if prob_rebote > float(entry.get("prob_rebote") or 0.0):
        entry["prob_rebote"] = prob_rebote
    if cerrada_ganadora:
        entry["cerrada_ganadora"] = True
        if fecha_cierre and (not entry["fecha_cierre"] or fecha_cierre < entry["fecha_cierre"]):
            entry["fecha_cierre"] = fecha_cierre
        if precio_cierre > 0:
            entry["precio_cierre"] = precio_cierre
        if subida_cierre_pct > float(entry.get("subida_cierre_pct") or 0.0):
            entry["subida_cierre_pct"] = subida_cierre_pct


def _mapear_columnas_header(ws, max_scan_rows=8):
    for r in range(1, min(max_scan_rows, ws.max_row) + 1):
        cols = {}
        for c in range(1, ws.max_column + 1):
            val = str(ws.cell(r, c).value or "").strip().upper()
            if val:
                cols[val] = c
        if any(k in cols for k in ("MONEDA", "TICKER", "SYMBOL", "PAR", "ACTIVO")):
            return r, cols
    return None, {}


def _buscar_col(cols_map, *patrones):
    for pat in patrones:
        for k, idx in cols_map.items():
            if pat == k or pat in k:
                return idx
    return None


def cargar_referencia_pre_explosion(historial_ganadoras=None):
    ref = {}
    hoy_str = ahora_art().strftime('%Y-%m-%d')

    primera_win_map = {}
    if isinstance(historial_ganadoras, dict):
        for f_str in sorted((historial_ganadoras.get("dias") or {}).keys()):
            for it in (historial_ganadoras.get("dias") or {}).get(f_str, []):
                mon_w = limpiar_ticker(it.get("ticker") or it.get("symbol"))
                if es_simbolo_valido(mon_w) and mon_w not in primera_win_map:
                    primera_win_map[mon_w] = f_str

    perlas = cargar_json_dict(HISTORIAL_PERLAS_FILE)
    pre_rep = cargar_json_dict(REPORTE_PRE_EXPLOSION_FILE)
    pre_ia_legacy = cargar_json_dict(DATOS_PRE_EXPLOSION_FILE)
    fecha_base_perlas_dt = parsear_fecha_segura(perlas.get("fecha", ""))
    fecha_base_perlas = fecha_base_perlas_dt.strftime('%Y-%m-%d') if fecha_base_perlas_dt else hoy_str

    # 1. JSON de Pre-Explosión (autopsia_ganadoras, trazabilidad, rankings)
    if isinstance(pre_rep, dict):
        for bloque_key in ("autopsia_ganadoras", "trazabilidad_patrones", "historial_detecciones"):
            bloque = pre_rep.get(bloque_key)
            if isinstance(bloque, dict):
                items_b = list(bloque.values())
            elif isinstance(bloque, list):
                items_b = bloque
            else:
                items_b = []

            for it in items_b:
                if not isinstance(it, dict):
                    continue
                base = limpiar_ticker(it.get("symbol") or it.get("ticker") or it.get("moneda") or it.get("base"))
                if not es_simbolo_valido(base):
                    continue
                f_dt = parsear_fecha_segura(
                    it.get("primera_deteccion")
                    or it.get("fecha_primera_deteccion")
                    or it.get("fecha_1ra_deteccion")
                    or it.get("fecha_deteccion")
                    or it.get("fecha_radar")
                    or it.get("fecha_verde")
                    or it.get("fecha")
                    or ""
                )
                f_str = f_dt.strftime('%Y-%m-%d') if f_dt else primera_win_map.get(base, hoy_str)
                p_val = float(
                    it.get("precio_deteccion")
                    or it.get("precio_inicial")
                    or it.get("precio_verde")
                    or it.get("precio_entrada_sug")
                    or it.get("precio_actual")
                    or 0.0
                )
                ruta_txt = str(
                    it.get("ruta_colores")
                    or it.get("secuencia_colores")
                    or it.get("escalo_color")
                    or it.get("camino_colores")
                    or it.get("secuencia")
                    or "🟢 -> 🔴"
                ).strip()
                sem_ini = str(it.get("semaforo_inicial") or it.get("etapa_inicial") or it.get("etapa") or "🟢").strip()
                prob_raw = float(it.get("prob_rebote_pct") or it.get("score_potencial_99") or it.get("probabilidad_pct") or 0.0)
                prob_norm = prob_raw / 100.0 if prob_raw > 1.0 else prob_raw
                es_cerrada = ("GANADORA" in str(it.get("estado") or "").upper()) or bool(it.get("fecha_ganadora"))
                f_cierre_dt = parsear_fecha_segura(it.get("fecha_ganadora") or it.get("fecha_cierre") or "")
                f_cierre = f_cierre_dt.strftime('%Y-%m-%d') if (es_cerrada and f_cierre_dt) else (hoy_str if es_cerrada else "")
                _registrar_en_ref(
                    ref, base, f_str, p_val, sem_ini,
                    secuencia=ruta_txt,
                    estructura=str(it.get("estructura_1d") or it.get("estructura_actual") or it.get("estado") or "Trazabilidad Pre-Explosión"),
                    prob_rebote=prob_norm,
                    cerrada_ganadora=es_cerrada,
                    fecha_cierre=f_cierre,
                    precio_cierre=float(it.get("precio_ganadora") or it.get("precio_actual") or 0.0) if es_cerrada else 0.0,
                    subida_cierre_pct=float(it.get("subida_24h_pct") or it.get("cambio_24h") or 0.0) if es_cerrada else 0.0,
                    fecha_es_real=bool(f_dt)
                )

        for lista_k, tag_e2 in [
            ("top_5_operar", "🔥 TOP5_ROJA_E2"),
            ("top_5_precision_trader", "🎯 TOP5_PRECISION_V82"),
            ("top_10_potencial", "👁️ TOP10_POTENCIAL_E2"),
            ("cerradas_ganadoras_hoy", "✅ CERRADA_GANADORA_V82"),
            ("top_rojo", "🔴 ROJO_E2"),
            ("top_amarillo", "🟡 AMARILLO_E2"),
            ("top_verde", "🟢 VERDE_E2")
        ]:
            for it in pre_rep.get(lista_k) or []:
                if not isinstance(it, dict):
                    continue
                base = limpiar_ticker(it.get("symbol") or it.get("ticker"))
                if not es_simbolo_valido(base):
                    continue
                f_dt = parsear_fecha_segura(
                    it.get("primera_deteccion")
                    or it.get("fecha_1ra_deteccion")
                    or it.get("fecha_deteccion")
                    or it.get("fecha_verde")
                    or ""
                )
                f_str = f_dt.strftime('%Y-%m-%d') if f_dt else hoy_str
                p_val = float(it.get("precio_deteccion") or it.get("precio_entrada_sug") or it.get("precio_verde") or it.get("precio_actual") or 0.0)
                prob_raw = float(it.get("score_potencial_99") or it.get("prob_rojo_pct") or it.get("prob_rebote_pct") or 0.0)
                prob_norm = prob_raw / 100.0 if prob_raw > 1.0 else prob_raw
                es_cerrada = ("GANADORA" in str(it.get("estado") or "").upper()) or (lista_k == "cerradas_ganadoras_hoy")
                sec_val = str(it.get("ruta_colores") or it.get("escalo_color") or tag_e2).strip()
                _registrar_en_ref(
                    ref, base, f_str, p_val, tag_e2,
                    secuencia=sec_val,
                    estructura=str(it.get("estructura_1d") or it.get("estructura_actual") or "Radar E2"),
                    prob_rebote=prob_norm,
                    cerrada_ganadora=es_cerrada,
                    fecha_cierre=hoy_str if es_cerrada else "",
                    precio_cierre=float(it.get("precio_actual") or 0.0) if es_cerrada else 0.0,
                    subida_cierre_pct=float(it.get("cambio_24h") or 0.0) if es_cerrada else 0.0,
                    fecha_es_real=bool(f_dt)
                )

    # 2. Historial de Perlas (Cazador -> Pre-Explosión)
    for fuente_dict, sem_def in [
        (perlas.get("graduadas_pre_explosion") or {}, "🟢 VERDE"),
        (perlas.get("activas") or {}, "🟢 CAZADOR_E1"),
        (perlas.get("posta") or {}, "🏆 TOP_E1"),
        (perlas.get("cerradas_ganadoras") or {}, "✅ CERRADA_GANADORA_V82"),
        (pre_ia_legacy if isinstance(pre_ia_legacy, dict) else {}, "🟢 VERDE")
    ]:
        if not isinstance(fuente_dict, dict):
            continue
        for k, val in fuente_dict.items():
            if not isinstance(val, dict):
                continue
            base = limpiar_ticker(val.get("symbol") or val.get("base") or k)
            if not es_simbolo_valido(base):
                continue
            f_dt = parsear_fecha_segura(val.get("primera_deteccion") or val.get("fecha_iso") or val.get("fecha") or "")
            f_str = f_dt.strftime('%Y-%m-%d') if f_dt else fecha_base_perlas
            p_val = float(val.get("precio_ref") or val.get("precio_entrada") or val.get("precio_inicial") or val.get("precio") or 0.0)
            sem_ini = str(val.get("etapa") or val.get("fase") or val.get("semaforo") or sem_def).strip()
            prob_raw = float(val.get("blindaje_pct") or val.get("prob_conv_est") or val.get("probabilidad_pct") or 0.0)
            prob_norm = prob_raw / 100.0 if prob_raw > 1.0 else prob_raw
            estado_u = str(val.get("estado") or sem_ini).upper()
            es_cerrada = ("GANADORA" in estado_u) or (sem_def == "✅ CERRADA_GANADORA_V82")
            f_cierre_dt = parsear_fecha_segura(val.get("fecha_ganadora") or val.get("fecha_cierre") or "")
            f_cierre = f_cierre_dt.strftime('%Y-%m-%d') if (es_cerrada and f_cierre_dt) else (hoy_str if es_cerrada else "")
            _registrar_en_ref(
                ref, base, f_str, p_val, sem_ini,
                secuencia=str(val.get("ruta_colores") or sem_ini),
                estructura=str(val.get("estructura_1d") or val.get("estado") or "Radar E1/E2"),
                prob_rebote=prob_norm,
                cerrada_ganadora=es_cerrada,
                fecha_cierre=f_cierre,
                precio_cierre=float(val.get("precio_ganadora") or val.get("precio_cierre") or 0.0) if es_cerrada else 0.0,
                subida_cierre_pct=float(val.get("subida_24h_pct") or val.get("cambio_24h") or 0.0) if es_cerrada else 0.0,
                fecha_es_real=bool(f_dt)
            )

    # 3. Excel de Cazador Táctico (incluye 4_RANKING_MONEDAS y 7_SEGUIMIENTO_GRADUADAS_30D con fechas reales)
    path_caz = buscar_archivo_repo(EXCEL_CAZADOR_FILE)
    if path_caz:
        try
