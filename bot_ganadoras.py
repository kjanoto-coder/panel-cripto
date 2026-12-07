#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT MONEDAS GANADORAS V6.10 UNIFICADA (TRAZABILIDAD HISTÓRICA REAL + ARCHIVO UNIFICADO PERSISTENTE + TRAMOS + SPOT PURO)
- Modo Espejo Real con Binance Spot 24h usando EXCL_BASE ampliado (sin bStocks ni tokens sintéticos)
- Hidrata automáticamente NOVIEMBRE 2026 / DICIEMBRE 2026 desde AUDITORIA_VERDE_GANADORAS_UNIFICADA_NOV_DIC.xlsx
- Trabaja de forma continua sobre AUDITORIA_VERDE_GANADORAS_UNIFICADA_NOV_DIC.xlsx sin pisar pestañas mensuales ya existentes
- Pestañas mensuales separadas por mes/año + hoja COMPARATIVA_MENSUAL y columna TIPO (SPOT_PURO / NO_SPOT)
- Cálculo de demora por tramos (0-10d, 11-25d, 26-45d, >45d), promedio, mediana y P75 sobre ACIERTOS confirmados
- CRUCE_Y_PATRONES lee historial_ganadoras.json, reporte_ia_pre_explosion.json (incluyendo autopsia_ganadoras),
  6_TRAZABILIDAD_Y_PATRONES / 12_AUTOPSIA_GANADORAS de Pre-Explosión y 4_RANKING_MONEDAS / 7_SEGUIMIENTO_GRADUADAS_30D
  de Cazador para reflejar la fecha histórica real más antigua de 1ª detección y ruta de colores (🟢 -> 🔴)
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
]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

try:
    from google import genai
except ImportError:
    try:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "google-genai"])
        from google import genai
    except Exception:
        genai = None

import requests
from requests.adapters import HTTPAdapter
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Ubicar raíz del repo si el script está dentro de una subcarpeta
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
for cand_dir in (SCRIPT_DIR, os.path.dirname(SCRIPT_DIR), os.getcwd()):
    if os.path.exists(os.path.join(cand_dir, ".git")) or os.path.exists(os.path.join(cand_dir, "historial_ganadoras.json")):
        os.chdir(cand_dir)
        break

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

# Archivo unificado principal (persistente y continuo)
EXCEL_UNIFICADA_NOV_DIC_FILE = "AUDITORIA_VERDE_GANADORAS_UNIFICADA_NOV_DIC.xlsx"
EXCEL_AUDITORIA_FILE = EXCEL_UNIFICADA_NOV_DIC_FILE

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
MES_NUM_POR_NOMBRE = {v: k for k, v in MESES_ES.items()}
DIAS_SEMANA_ES = {
    0: "LUNES", 1: "MARTES", 2: "MIERCOLES", 3: "JUEVES",
    4: "VIERNES", 5: "SABADO", 6: "DOMINGO"
}

EXCL_STABLES_FIAT = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT"
}

EXCL_BASE = EXCL_STABLES_FIAT | {
    "BNCB", "SNXXB", "INTWB", "TQQQB", "SOXSB", "SOXLB", "MINIMAXB",
    "QNTB", "MVLLB", "MRNAB", "ANTB", "BOTB", "USARB",
    "SKDDB", "CBRSB", "UVXYB", "MUUB", "SHAZB",
    "BAAPL", "BAMZN", "BGOOGL", "BMSFT", "BTSLA", "BNVDA", "BMETA", "BNFLX",
    "BCOIN", "BMSTR", "BHOOD", "BPLTR", "BAMD", "BINTC", "BUBER", "BSHOP",
    "BSPY", "BQQQ", "BGLD", "BSLV", "BIWM", "BDIA", "BARKK"
}

BSTOCK_SUBYACENTES = {
    "AAPL", "AMZN", "GOOG", "GOOGL", "MSFT", "TSLA", "NVDA", "META", "NFLX",
    "COIN", "MSTR", "HOOD", "PLTR", "INTC", "UBER", "SHOP", "PYPL", "DIS", "BA",
    "AMD", "SNXX", "INTW", "TQQQ", "SOXS", "SOXL", "SKDD", "QNT", "MVLL", "MRNA",
    "ANT", "BOT", "USAR", "CBRS", "UVXY", "MUU", "SHAZ", "SPY", "QQQ", "GLD",
    "SLV", "IWM", "DIA", "ARKK", "BNC", "MINIMAX"
}


def ahora_art():
    return datetime.now(TZ_ART)


def limpiar_ticker(raw_val):
    s = str(raw_val or "").upper().strip()
    s = re.sub(r"[^A-Z0-9]", "", s)
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    return s


def es_simbolo_valido(base):
    base = limpiar_ticker(base)
    if not base or base in EXCL_BASE:
        return False
    if not re.match(r"^[A-Z0-9]+$", base):
        return False
    if re.search(r"(UP|DOWN|BULL|BEAR)$", base) and len(base) > 4:
        return False
    if len(base) >= 4 and base.startswith("B") and base[1:] in BSTOCK_SUBYACENTES:
        return False
    if len(base) >= 4 and base.endswith("B") and base[:-1] in BSTOCK_SUBYACENTES:
        return False
    return True


def es_spot_puro_operativo(base):
    b = limpiar_ticker(base)
    if not es_simbolo_valido(b):
        return False
    if len(b) > 2 and b.endswith("B") and b not in {"BNB"}:
        return False
    return True


def _percentil_lineal(valores, pct):
    if not valores:
        return None
    s = sorted(float(v) for v in valores)
    if len(s) == 1:
        return round(s[0], 1)
    pos = (len(s) - 1) * (pct / 100.0)
    lo = int(pos)
    hi = min(len(s) - 1, lo + 1)
    frac = pos - lo
    return round(s[lo] + (s[hi] - s[lo]) * frac, 1)


def resumir_tramos_demora(demoras):
    tramos = {
        "0-10d": 0,
        "11-25d": 0,
        "26-45d": 0,
        ">45d": 0
    }
    for d in demoras:
        if d is None:
            continue
        val = int(d)
        if val <= 10:
            tramos["0-10d"] += 1
        elif val <= 25:
            tramos["11-25d"] += 1
        elif val <= 45:
            tramos["26-45d"] += 1
        else:
            tramos[">45d"] += 1
    return tramos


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
    m_iso = re.search(r"(\d{4}[-/]\d{2}[-/]\d{2})", txt)
    if m_iso:
        cand = m_iso.group(1).replace("/", "-")
        try:
            return datetime.strptime(cand, "%Y-%m-%d").date()
        except Exception:
            pass
    m_lat = re.search(r"(\d{2}/\d{2}/\d{4})", txt)
    if m_lat:
        try:
            return datetime.strptime(m_lat.group(1), "%d/%m/%Y").date()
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


def resolver_archivo_unificado():
    ruta = buscar_archivo_repo(EXCEL_UNIFICADA_NOV_DIC_FILE)
    return ruta if ruta else EXCEL_UNIFICADA_NOV_DIC_FILE


def cargar_json_dict(nombre_archivo):
    ruta = buscar_archivo_repo(nombre_archivo)
    if not ruta:
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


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


def _extraer_dias_desde_hoja_unificada(ws, anio_def=2026, mes_def=11):
    """Lee bloques diarios desde hojas tipo NOVIEMBRE 2026 / DICIEMBRE 2026 (formato fila o cuadrícula)."""
    hdr_row, cols = _mapear_columnas_header(ws, max_scan_rows=8)
    agrupados = {}

    if hdr_row:
        c_bloque = _buscar_col(cols, "BLOQUE")
        c_rank = _buscar_col(cols, "RANK", "N°")
        c_mon = _buscar_col(cols, "MONEDA", "TICKER", "NOMBRE")
        c_base = _buscar_col(cols, "BASE_0", "BASE 0%", "BASE")
        c_act = _buscar_col(cols, "ACTUAL", "$ ACTUAL", "PRECIO")
        c_pct = _buscar_col(cols, "PCT_SUBIDA", "% SUBIDA", "SUBIDA", "CAMBIO")
        if c_bloque and c_mon and c_act and c_pct:
            for r in range(hdr_row + 1, ws.max_row + 1):
                bloque = str(ws.cell(r, c_bloque).value or "").strip().upper()
                if not bloque or bloque.startswith("RESUMEN SEMANAL"):
                    continue
                m = re.match(r"^(\d{1,2})\s+([A-ZÁÉÍÓÚ]+)\b", bloque)
                if not m:
                    continue
                dia_num = int(m.group(1))
                mes_nom = m.group(2).replace("Í", "I").replace("É", "E").replace("Ó", "O").replace("Á", "A").replace("Ú", "U")
                mes_num = MES_NUM_POR_NOMBRE.get(mes_nom, mes_def)
                if not (1 <= dia_num <= 31):
                    continue
                try:
                    f_dt = datetime(anio_def, mes_num, dia_num).date()
                except ValueError:
                    continue

                base = limpiar_ticker(ws.cell(r, c_mon).value)
                if not es_simbolo_valido(base):
                    continue

                f_str = f_dt.strftime("%Y-%m-%d")
                p_act = float(ws.cell(r, c_act).value or 0.0)
                p_base_raw = float(ws.cell(r, c_base).value or 0.0) if c_base else 0.0
                pct_raw = float(ws.cell(r, c_pct).value or 0.0)
                cambio_pct = round(pct_raw * 100.0 if abs(pct_raw) <= 1.5 else pct_raw, 2)
                p_base = calcular_precio_base_0(p_act, cambio_pct, p_base_raw)
                rank_val = int(ws.cell(r, c_rank).value or (len(agrupados.get(f_str, [])) + 1)) if c_rank else (len(agrupados.get(f_str, [])) + 1)

                agrupados.setdefault(f_str, []).append({
                    "symbol": f"{base}USDT",
                    "ticker": base,
                    "es_spot_puro": es_spot_puro_operativo(base),
                    "precio_base": p_base,
                    "precio": p_act,
                    "cambio_24h": cambio_pct,
                    "rank": rank_val
                })

    # Soporte adicional para bloques en cuadrícula horizontal (día | MES - DIA | N° | NOMBRE | Base 0% | $ Actual | % subida)
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column - 3):
            dia_val = ws.cell(r, c).value
            lbl_val = str(ws.cell(r, c + 1).value or "").strip().upper()
            if isinstance(dia_val, int) and 1 <= dia_val <= 31 and (" - " in lbl_val):
                mes_part = lbl_val.split(" - ")[0].strip()
                mes_norm = mes_part.replace("Í", "I").replace("É", "E").replace("Ó", "O").replace("Á", "A").replace("Ú", "U")
                mes_num = MES_NUM_POR_NOMBRE.get(mes_norm, mes_def)
                try:
                    f_dt = datetime(anio_def, mes_num, dia_val).date()
                except ValueError:
                    continue
                f_str = f_dt.strftime("%Y-%m-%d")
                if str(ws.cell(r + 1, c + 1).value or "").strip().upper() in ("NOMBRE", "MONEDA"):
                    rr = r + 2
                    rank_idx = 0
                    while rr <= ws.max_row:
                        mon_raw = ws.cell(rr, c + 1).value
                        if mon_raw is None or str(mon_raw).strip() == "":
                            break
                        base = limpiar_ticker(mon_raw)
                        if es_simbolo_valido(base):
                            rank_idx += 1
                            p_base_v = float(ws.cell(rr, c + 2).value or 0.0)
                            p_act_v = float(ws.cell(rr, c + 3).value or 0.0)
                            pct_raw = float(ws.cell(rr, c + 4).value or 0.0)
                            cambio_pct = round(pct_raw * 100.0 if abs(pct_raw) <= 1.5 else pct_raw, 2)
                            p_base = calcular_precio_base_0(p_act_v, cambio_pct, p_base_v)
                            agrupados.setdefault(f_str, []).append({
                                "symbol": f"{base}USDT",
                                "ticker": base,
                                "es_spot_puro": es_spot_puro_operativo(base),
                                "precio_base": p_base,
                                "precio": p_act_v,
                                "cambio_24h": cambio_pct,
                                "rank": rank_idx
                            })
                        rr += 1

    out = {}
    for f_str, items in agrupados.items():
        items.sort(key=lambda x: x["rank"])
        out[f_str] = items[:20]
    return out


def hidratar_historial_desde_archivos_previos(historial):
    """
    Asegura que los días históricos presentes en AUDITORIA_VERDE_GANADORAS_UNIFICADA_NOV_DIC.xlsx
    queden cargados en historial['dias'].
    """
    dias_dict = historial.setdefault("dias", {})
    agregados = 0
    ruta_unif = resolver_archivo_unificado()

    if ruta_unif and os.path.exists(ruta_unif):
        try:
            wb = openpyxl.load_workbook(ruta_unif, data_only=True)
            for sname in wb.sheetnames:
                u = sname.upper()
                if "NOVIEMBRE" in u or "DICIEMBRE" in u:
                    m_yr = re.search(r"20\d{2}", u)
                    yr = int(m_yr.group(0)) if m_yr else 2026
                    mes_def = 11 if "NOVIEMBRE" in u else 12
                    extraidos = _extraer_dias_desde_hoja_unificada(wb[sname], anio_def=yr, mes_def=mes_def)
                    for f_str, lista in extraidos.items():
                        if lista and len(dias_dict.get(f_str, [])) == 0:
                            dias_dict[f_str] = lista
                            agregados += 1
        except Exception as e:
            print(f"⚠️ Error leyendo historial previo desde {ruta_unif}: {e}")

    if agregados > 0:
        guardar_historial_ganadoras(historial)
        print(f"✅ Historial hidratado con {agregados} días desde {ruta_unif}.")
    return agregados > 0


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
            with open(ruta_hist, "r", encoding="utf-8") as f:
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
                        dias_limpios[f_dt.strftime("%Y-%m-%d")] = lista_filtrada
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
                            info["fecha_verde"] = f_v.strftime("%Y-%m-%d")
                            reg_limpio[f"{base_sym}USDT"] = info
                base["registro_verdes"] = reg_limpio
        except Exception as e:
            print(f"⚠️ Error cargando {HISTORIAL_GANADORAS_FILE}: {e}")
    return base


def guardar_historial_ganadoras(historial):
    try:
        with open(HISTORIAL_GANADORAS_FILE, "w", encoding="utf-8") as f:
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
        f_str = cursor.strftime("%Y-%m-%d")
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
                    f_str = datetime.fromtimestamp(close_ts_ms / 1000.0, tz=TZ_ART).strftime("%Y-%m-%d")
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
    f_norm = f_dt.strftime("%Y-%m-%d")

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


def cargar_referencia_pre_explosion(historial_ganadoras=None):
    ref = {}
    hoy_str = ahora_art().strftime("%Y-%m-%d")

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
    fecha_base_perlas = fecha_base_perlas_dt.strftime("%Y-%m-%d") if fecha_base_perlas_dt else hoy_str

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
                f_str = f_dt.strftime("%Y-%m-%d") if f_dt else primera_win_map.get(base, hoy_str)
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
                f_cierre = f_cierre_dt.strftime("%Y-%m-%d") if (es_cerrada and f_cierre_dt) else (hoy_str if es_cerrada else "")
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
                f_str = f_dt.strftime("%Y-%m-%d") if f_dt else hoy_str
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
            f_str = f_dt.strftime("%Y-%m-%d") if f_dt else fecha_base_perlas
            p_val = float(val.get("precio_ref") or val.get("precio_entrada") or val.get("precio_inicial") or val.get("precio") or 0.0)
            sem_ini = str(val.get("etapa") or val.get("fase") or val.get("semaforo") or sem_def).strip()
            prob_raw = float(val.get("blindaje_pct") or val.get("prob_conv_est") or val.get("probabilidad_pct") or 0.0)
            prob_norm = prob_raw / 100.0 if prob_raw > 1.0 else prob_raw
            estado_u = str(val.get("estado") or sem_ini).upper()
            es_cerrada = ("GANADORA" in estado_u) or (sem_def == "✅ CERRADA_GANADORA_V82")
            f_cierre_dt = parsear_fecha_segura(val.get("fecha_ganadora") or val.get("fecha_cierre") or "")
            f_cierre = f_cierre_dt.strftime("%Y-%m-%d") if (es_cerrada and f_cierre_dt) else (hoy_str if es_cerrada else "")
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

    path_caz = buscar_archivo_repo(EXCEL_CAZADOR_FILE)
    if path_caz:
        try:
            wb_caz = openpyxl.load_workbook(path_caz, data_only=True)
            for sname in wb_caz.sheetnames:
                ws = wb_caz[sname]
                hdr_row, cols = _mapear_columnas_header(ws, max_scan_rows=8)
                if not hdr_row:
                    continue
                c_mon = _buscar_col(cols, "MONEDA", "TICKER", "SYMBOL", "PAR")
                c_f1 = _buscar_col(cols, "1ª DETECC", "1A DETECC", "PRIMERA DETECC", "FECHA DETECC", "FECHA INGRESO", "FECHA")
                c_p = _buscar_col(cols, "PRECIO INIC", "PRECIO RADAR", "PRECIO DETECC", "PRECIO ENTRADA", "PRECIO")
                c_est = _buscar_col(cols, "ESTADO", "ETAPA", "CATEGORIA", "SEMAFORO")
                c_sec = _buscar_col(cols, "SECUENCIA", "RUTA", "ESCALO")
                if not c_mon or not c_f1:
                    continue
                for r in range(hdr_row + 1, ws.max_row + 1):
                    mon = limpiar_ticker(ws.cell(r, c_mon).value)
                    if not es_simbolo_valido(mon):
                        continue
                    f_dt = parsear_fecha_segura(ws.cell(r, c_f1).value)
                    if not f_dt:
                        continue
                    p_raw = ws.cell(r, c_p).value if c_p else None
                    p_val = float(p_raw) if isinstance(p_raw, (int, float)) else 0.0
                    cat = str(ws.cell(r, c_est).value or "🟢 CAZADOR_E1").strip() if c_est else "🟢 CAZADOR_E1"
                    sec = str(ws.cell(r, c_sec).value or cat).strip() if c_sec else cat
                    _registrar_en_ref(
                        ref, mon, f_dt.strftime("%Y-%m-%d"), p_val, cat,
                        secuencia=sec, estructura=f"Cazador ({sname})", fecha_es_real=True
                    )
        except Exception as e:
            print(f"⚠️ Error leyendo referencia desde {path_caz}: {e}")

    path_pre = buscar_archivo_repo(EXCEL_PRE_EXPLOSION_UNIFICADO_FILE) or buscar_archivo_repo(EXCEL_PRE_EXPLOSION_FILE)
    if path_pre:
        try:
            wb = openpyxl.load_workbook(path_pre, data_only=True)
            hojas_prioritarias = [
                s for s in wb.sheetnames
                if any(tag in s.upper() for tag in ("TRAZABILIDAD", "AUTOPSIA", "CORTE_NUEVO", "CHECKLIST", "TOP_OPERATIVO", "PRECISION"))
            ]
            for sname in hojas_prioritarias:
                ws = wb[sname]
                hdr_row, cols = _mapear_columnas_header(ws, max_scan_rows=8)
                if not hdr_row:
                    continue
                c_mon = _buscar_col(cols, "MONEDA", "TICKER", "SYMBOL", "PAR")
                c_f1 = _buscar_col(cols, "1ª DETECC", "1A DETECC", "1ª FECHA", "PRIMERA", "FECHA DETECC", "FECHA RADAR", "FECHA")
                c_p = _buscar_col(cols, "PRECIO INIC", "PRECIO DETECC", "PRECIO RADAR", "PRECIO ENTRADA", "PRECIO")
                c_est = _buscar_col(cols, "ESTADO", "ETAPA", "SEMAFORO")
                c_sec = _buscar_col(cols, "RUTA", "SECUENCIA", "CAMINO", "ESCALO")
                c_prob = _buscar_col(cols, "PROB", "POTENCIAL", "SCORE")
                if not c_mon:
                    continue
                for r in range(hdr_row + 1, ws.max_row + 1):
                    mon = limpiar_ticker(ws.cell(r, c_mon).value)
                    if not es_simbolo_valido(mon):
                        continue
                    f_dt = parsear_fecha_segura(ws.cell(r, c_f1).value) if c_f1 else None
                    f_str = f_dt.strftime("%Y-%m-%d") if f_dt else hoy_str
                    p_raw = ws.cell(r, c_p).value if c_p else None
                    p_val = float(p_raw) if isinstance(p_raw, (int, float)) else 0.0
                    etapa = str(ws.cell(r, c_est).value or "🟢 PRE_EXP").strip() if c_est else "🟢 PRE_EXP"
                    sec_txt = str(ws.cell(r, c_sec).value or etapa).strip() if c_sec else etapa
                    pr_raw = ws.cell(r, c_prob).value if c_prob else None
                    prob_b = 0.0
                    if isinstance(pr_raw, (int, float)):
                        prob_b = float(pr_raw) / 100.0 if float(pr_raw) > 1.0 else float(pr_raw)
                    es_cerrada = "GANADORA" in etapa.upper() or "AUTOPSIA" in sname.upper()
                    _registrar_en_ref(
                        ref, mon, f_str, p_val, etapa,
                        secuencia=sec_txt, estructura=f"Pre-Exp ({sname})",
                        prob_rebote=prob_b, cerrada_ganadora=es_cerrada,
                        fecha_cierre=hoy_str if es_cerrada else "",
                        fecha_es_real=bool(f_dt)
                    )
        except Exception as e:
            print(f"⚠️ Error leyendo referencia desde {path_pre}: {e}")

    ruta_unif = resolver_archivo_unificado()
    if ruta_unif and os.path.exists(ruta_unif):
        try:
            wb_u = openpyxl.load_workbook(ruta_unif, data_only=True)
            for sname in wb_u.sheetnames:
                u = sname.upper()
                if "NOVIEMBRE" not in u and "DICIEMBRE" not in u:
                    continue
                ws = wb_u[sname]
                hdr_row, cols = _mapear_columnas_header(ws, max_scan_rows=8)
                if not hdr_row:
                    continue
                c_mon = _buscar_col(cols, "MONEDA", "TICKER")
                c_en_rad = _buscar_col(cols, "EN_RADAR_PRE_EXP", "EN RADAR")
                c_f_rad = _buscar_col(cols, "1ª_FECHA_RADAR", "FECHA RADAR", "1ª DETECC")
                c_cat = _buscar_col(cols, "CATEGORÍA_RADAR", "CATEGORIA_RADAR", "CATEGORIA")
                c_sec = _buscar_col(cols, "SECUENCIA_COLORES", "SECUENCIA")
                c_prob = _buscar_col(cols, "PROB_REBOTE", "PROB")
                if not c_mon:
                    continue
                for r in range(hdr_row + 1, ws.max_row + 1):
                    mon = limpiar_ticker(ws.cell(r, c_mon).value)
                    if not es_simbolo_valido(mon):
                        continue
                    en_rad_txt = str(ws.cell(r, c_en_rad).value or "").strip() if c_en_rad else ""
                    f_rad_dt = parsear_fecha_segura(ws.cell(r, c_f_rad).value) if c_f_rad else None
                    if not f_rad_dt and "SÍ" not in en_rad_txt.upper() and "SI" not in en_rad_txt.upper():
                        continue
                    f_rad_str = f_rad_dt.strftime("%Y-%m-%d") if f_rad_dt else ""
                    if not f_rad_str:
                        continue
                    cat_txt = str(ws.cell(r, c_cat).value or "🟢 VERDE").strip() if c_cat else "🟢 VERDE"
                    sec_txt = str(ws.cell(r, c_sec).value or cat_txt).strip() if c_sec else cat_txt
                    pr_raw = ws.cell(r, c_prob).value if c_prob else None
                    prob_b = 0.0
                    if isinstance(pr_raw, (int, float)):
                        prob_b = float(pr_raw) / 100.0 if float(pr_raw) > 1.0 else float(pr_raw)
                    _registrar_en_ref(
                        ref, mon, f_rad_str, 0.0, cat_txt,
                        secuencia=sec_txt, estructura=f"Unificada ({sname})",
                        prob_rebote=prob_b, fecha_es_real=True
                    )
        except Exception as e:
            print(f"⚠️ Error leyendo radar desde {ruta_unif}: {e}")

    return ref


def absorber_verdes_desde_pre_explosion(historial, mapa_actual, ref_pre_exp=None):
    reg = historial.setdefault("registro_verdes", {})

    if isinstance(ref_pre_exp, dict):
        for mon, info_p in ref_pre_exp.items():
            mon = limpiar_ticker(mon)
            sym = f"{mon}USDT"
            if not es_simbolo_valido(mon):
                continue
            f_dt = parsear_fecha_segura(info_p.get("primera_fecha", ""))
            if not f_dt:
                continue
            f_p = f_dt.strftime("%Y-%m-%d")
            p_p = float(info_p.get("precio_radar") or 0.0) or float(mapa_actual.get(sym, {}).get("precio", 0.0))
            sem_u = str(info_p.get("sem_ini", "")).upper()
            es_oro = ("ORO" in sem_u) or ("ROJ" in sem_u) or ("TOP5" in sem_u) or ("PRECISION" in sem_u)
            cerrada_v82 = bool(info_p.get("cerrada_ganadora"))

            if sym not in reg:
                reg[sym] = {
                    "symbol": sym,
                    "ticker": mon,
                    "fecha_verde": f_p,
                    "ts_verde": f"{f_p} 00:00",
                    "precio_verde": p_p,
                    "sem_ini": info_p.get("sem_ini", "🟢 VERDE"),
                    "es_oro": es_oro,
                    "estado": "PENDIENTE",
                    "fecha_ganadora": "",
                    "precio_ganadora": 0.0,
                    "subida_real_pct": 0.0,
                    "subida_24h_dia_pct": 0.0,
                    "dias_demora": None
                }
            else:
                f_reg_dt = parsear_fecha_segura(reg[sym].get("fecha_verde", ""))
                if f_reg_dt and f_dt < f_reg_dt:
                    reg[sym]["fecha_verde"] = f_p
                    reg[sym]["ts_verde"] = f"{f_p} 00:00"
                    if float(info_p.get("precio_radar") or 0.0) > 0:
                        reg[sym]["precio_verde"] = float(info_p["precio_radar"])
                    if reg[sym].get("estado") == "ACIERTO":
                        f_win_dt = parsear_fecha_segura(reg[sym].get("fecha_ganadora", ""))
                        if f_win_dt:
                            reg[sym]["dias_demora"] = max(0, (f_win_dt - f_dt).days)
                            p_v = float(reg[sym].get("precio_verde") or 0.0)
                            p_w = float(reg[sym].get("precio_ganadora") or 0.0)
                            if p_v > 0 and p_w > 0:
                                reg[sym]["subida_real_pct"] = round(((p_w - p_v) / p_v) * 100, 2)

            if cerrada_v82 and reg[sym].get("estado") != "ACIERTO":
                f_cierre_dt = parsear_fecha_segura(info_p.get("fecha_cierre", "")) or ahora_art().date()
                f_cierre_str = max(f_p, f_cierre_dt.strftime("%Y-%m-%d"))
                p_cierre = float(info_p.get("precio_cierre") or mapa_actual.get(sym, {}).get("precio") or p_p)
                sub_24 = float(info_p.get("subida_cierre_pct") or mapa_actual.get(sym, {}).get("cambio_24h") or UMBRAL_GANADORA_PCT)
                reg[sym]["estado"] = "ACIERTO"
                reg[sym]["fecha_ganadora"] = f_cierre_str
                reg[sym]["precio_ganadora"] = p_cierre
                reg[sym]["subida_real_pct"] = round(((p_cierre - p_p) / p_p) * 100, 2) if p_p > 0 else sub_24
                reg[sym]["subida_24h_dia_pct"] = sub_24
                reg[sym]["dias_demora"] = max(0, (parsear_fecha_segura(f_cierre_str) - parsear_fecha_segura(reg[sym]["fecha_verde"])).days)

    perlas = cargar_json_dict(HISTORIAL_PERLAS_FILE)
    if isinstance(perlas, dict) and perlas:
        f_perlas_dt = parsear_fecha_segura(perlas.get("fecha", "")) or ahora_art().date()
        fecha_perlas = f_perlas_dt.strftime("%Y-%m-%d")
        verdes = set(perlas.get("verdes_hoy", []))
        oros = set(perlas.get("oro_hoy", []))
        for sym_raw in (verdes | oros):
            base = limpiar_ticker(sym_raw)
            if not es_simbolo_valido(base):
                continue
            sym = f"{base}USDT"
            es_oro = sym_raw in oros
            if sym not in reg:
                precio_in = mapa_actual.get(sym, {}).get("precio", 0.0)
                reg[sym] = {
                    "symbol": sym,
                    "ticker": base,
                    "fecha_verde": fecha_perlas,
                    "ts_verde": ahora_art().strftime("%Y-%m-%d %H:%M"),
                    "precio_verde": precio_in,
                    "sem_ini": "🏆 TOP ORO" if es_oro else "🟢 VERDE",
                    "es_oro": es_oro,
                    "estado": "PENDIENTE",
                    "fecha_ganadora": "",
                    "precio_ganadora": 0.0,
                    "subida_real_pct": 0.0,
                    "subida_24h_dia_pct": 0.0,
                    "dias_demora": None
                }
            elif es_oro and not reg[sym].get("es_oro"):
                reg[sym]["es_oro"] = True


def construir_tabla_cruce_y_patrones(historial, mapa_actual, ref_pre_exp):
    dias_dict = historial.get("dias", {})
    por_moneda = {}
    for f_str in sorted(dias_dict.keys()):
        for it in dias_dict.get(f_str, []):
            mon = limpiar_ticker(it.get("ticker") or it.get("symbol"))
            if not mon or not es_simbolo_valido(mon):
                continue
            p_base = calcular_precio_base_0(it.get("precio", 0.0), it.get("cambio_24h", 0.0), it.get("precio_base", 0.0))
            p_act = float(it.get("precio", 0.0))
            p_hi = float(it.get("high") or p_act)
            p_lo = float(it.get("low") or p_base)
            rec = por_moneda.setdefault(mon, {
                "moneda": mon,
                "symbol": f"{mon}USDT",
                "es_spot_puro": es_spot_puro_operativo(mon),
                "veces": 0,
                "primera_fecha": f_str,
                "ultima_fecha": f_str,
                "base": p_base,
                "min": min([x for x in (p_base, p_act, p_lo) if x > 0], default=p_base),
                "max": max([x for x in (p_base, p_act, p_hi) if x > 0], default=p_act),
                "mejor_pct": float(it.get("cambio_24h", 0.0))
            })
            rec["veces"] += 1
            rec["ultima_fecha"] = f_str
            rec["mejor_pct"] = max(rec["mejor_pct"], float(it.get("cambio_24h", 0.0)))
            for cand_p in (p_base, p_act, p_lo):
                if cand_p > 0 and (rec["min"] <= 0 or cand_p < rec["min"]):
                    rec["min"] = cand_p
            for cand_p in (p_base, p_act, p_hi):
                if cand_p > rec["max"]:
                    rec["max"] = cand_p

    filas = []
    for mon, r in por_moneda.items():
        if not es_simbolo_valido(mon):
            continue
        actual_live = mapa_actual.get(r["symbol"], {})
        p_actual = float(actual_live.get("precio") or r["max"])
        if p_actual > r["max"]:
            r["max"] = p_actual
        if p_actual > 0 and (r["min"] <= 0 or p_actual < r["min"]):
            r["min"] = p_actual

        rango = r["max"] - r["min"]
        pos_rango = ((p_actual - r["min"]) / rango) if rango > 0 else 0.5
        pos_rango = max(0.0, min(1.0, pos_rango))
        pct_24h = float(actual_live.get("cambio_24h", 0.0))

        if pos_rango <= 0.30 and abs(pct_24h) <= 6.0:
            estado_lat = "🔄 LATERALIZANDO EN PISO"
        elif 0.30 < pos_rango <= 0.60 and abs(pct_24h) <= 6.0:
            estado_lat = "🧱 LATERALIZANDO / ACUMULANDO"
        elif pct_24h >= UMBRAL_GANADORA_PCT or (pos_rango >= 0.70 and pct_24h > 5.0):
            estado_lat = "🚀 IMPULSO / EXPANSIÓN"
        elif pos_rango >= 0.70 and pct_24h <= 5.0:
            estado_lat = "⚠️ ZONA ALTA / CONSOLIDANDO"
        else:
            estado_lat = "📉 EN RETROCESO"

        pre = ref_pre_exp.get(mon)
        if pre:
            f_rad_raw = pre.get("primera_fecha", "-")
            f_rad_ult = pre.get("ultima_fecha", f_rad_raw)
            d_ant = None
            try:
                d_ant = (
                    datetime.strptime(r["primera_fecha"], "%Y-%m-%d").date()
                    - datetime.strptime(f_rad_raw, "%Y-%m-%d").date()
                ).days
            except Exception:
                d_ant = None

            f_rad = f_rad_raw if f_rad_raw and f_rad_raw != "-" else "-"
            if f_rad == "-":
                ant_txt = "Sin fecha previa"
            elif d_ant is not None and d_ant > 0:
                ant_txt = f"{d_ant}d antes"
            elif d_ant == 0:
                ant_txt = "0d (Mismo día)"
            elif d_ant is not None and d_ant < 0:
                ant_txt = f"Post-win ({abs(d_ant)}d)"
            else:
                ant_txt = "-"

            en_radar_txt = "✅ SÍ"
            sec_raw = str(pre.get("secuencia", "-") or "-")
            if sec_raw == "-" and f_rad != "-":
                sec_txt = pre.get("sem_ini") or "🟢 -> 🔴"
            elif sec_raw.strip() in ("🔴", "🔴 ROJO") and ant_txt in ("0d (Mismo día)", "Sin fecha previa", "-"):
                sec_txt = f"{sec_raw} (Ruptura directa)"
            elif f_rad != "-":
                sec_txt = sec_raw if f_rad_ult == f_rad else f"{sec_raw} (Últ: {f_rad_ult[5:]})"
            else:
                sec_txt = sec_raw
            prob_txt = f"{pre.get('prob_rebote', 0.0)*100:.0f}%" if pre.get("prob_rebote") else "-"
        else:
            f_rad = "-"
            ant_txt = "-"
            en_radar_txt = "➖ NO"
            sec_txt = "Fuera de radar previo"
            prob_txt = "-"

        filas.append({
            "moneda": mon,
            "es_spot_puro": r["es_spot_puro"],
            "veces": r["veces"],
            "primera_fecha": r["primera_fecha"],
            "ultima_fecha": r["ultima_fecha"],
            "base": r["base"],
            "min": r["min"],
            "max": r["max"],
            "actual": p_actual,
            "pos_rango": round(pos_rango, 3),
            "estado_lat": estado_lat,
            "en_radar": en_radar_txt,
            "fecha_radar": f_rad,
            "anticipacion": ant_txt,
            "secuencia": sec_txt,
            "prob_rebote": prob_txt
        })

    filas.sort(key=lambda x: (-x["veces"], x["pos_rango"], x["moneda"]))
    return filas


def sincronizar_con_radar_pre_explosion(segunda_ola, historial, mapa_actual):
    ruta_perlas = buscar_archivo_repo(HISTORIAL_PERLAS_FILE)
    if not ruta_perlas:
        return
    try:
        with open(ruta_perlas, "r", encoding="utf-8") as f:
            perlas = json.load(f)
        if not isinstance(perlas, dict):
            return

        hoy_str = ahora_art().strftime("%Y-%m-%d")
        corta_str = ahora_art().strftime("%d/%m")
        sugeridas = {}

        for item in segunda_ola[:5]:
            base = limpiar_ticker(item.get("ticker") or item.get("symbol"))
            if not es_spot_puro_operativo(base):
                continue
            sym = f"{base}USDT"
            if float(item.get("cambio_hoy", 0.0)) >= UMBRAL_GANADORA_PCT:
                continue
            sugeridas[sym] = {
                "symbol": sym,
                "base": base,
                "precio_ref": item["precio_actual"],
                "retroceso_pico_pct": item["retroceso_pct"],
                "veces_semana": item["veces"],
                "fecha_iso": hoy_str,
                "fecha_corta": corta_str,
                "origen": "SEGUNDA_OLA_GANADORAS_V610"
            }

        perlas["sugerencias_segunda_ola"] = sugeridas

        cerradas_v82 = perlas.get("cerradas_ganadoras")
        if not isinstance(cerradas_v82, dict):
            cerradas_v82 = {}
        reg = historial.get("registro_verdes", {})
        for sym, info in reg.items():
            base = limpiar_ticker(info.get("ticker") or sym)
            if not es_simbolo_valido(base):
                continue
            if info.get("estado") == "ACIERTO":
                cerradas_v82[f"{base}USDT"] = {
                    "symbol": f"{base}USDT",
                    "base": base,
                    "estado": "GANADORA",
                    "fecha_radar": info.get("fecha_verde"),
                    "fecha_ganadora": info.get("fecha_ganadora"),
                    "precio_ganadora": info.get("precio_ganadora"),
                    "subida_24h_pct": info.get("subida_24h_dia_pct"),
                    "dias_demora": info.get("dias_demora")
                }
        perlas["cerradas_ganadoras"] = cerradas_v82

        with open(ruta_perlas, "w", encoding="utf-8") as f:
            json.dump(perlas, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ No se pudo sincronizar con {HISTORIAL_PERLAS_FILE}: {e}")


def obtener_simbolos_spot_activos(session):
    urls = [
        "https://api.binance.com/api/v3/exchangeInfo",
        "https://data-api.binance.vision/api/v3/exchangeInfo"
    ]
    for url in urls:
        try:
            res = session.get(url, timeout=12)
            if res.status_code == 200:
                data = res.json()
                activos = {
                    s.get("symbol")
                    for s in data.get("symbols", [])
                    if s.get("status") == "TRADING"
                    and s.get("isSpotTradingAllowed", True)
                    and s.get("quoteAsset") == "USDT"
                    and es_simbolo_valido(s.get("baseAsset", ""))
                }
                if activos:
                    return activos
        except Exception as e:
            print(f"⚠️ Error exchangeInfo {url}: {e}")
    return set()


def obtener_orden_ranking_binance(session):
    urls = [
        "https://www.binance.com/bapi/composite/v1/public/marketing/symbol/list",
        "https://www.binance.com/bapi/asset/v2/public/asset-service/product/get-products?includeEtf=false"
    ]
    orden_map = {}
    for url in urls:
        try:
            r = session.get(url, timeout=8)
            if r.status_code == 200:
                payload = r.json()
                items = payload.get("data") if isinstance(payload, dict) else []
                if isinstance(items, list):
                    for idx, it in enumerate(items):
                        sym = str(it.get("symbol") or it.get("s") or "").upper()
                        if sym.endswith("USDT") and sym not in orden_map:
                            orden_map[sym] = idx
                if orden_map:
                    return orden_map
        except Exception:
            continue
    return orden_map


def obtener_datos_binance(session):
    urls = [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr"
    ]
    for url in urls:
        try:
            res = session.get(url, timeout=15)
            if res.status_code == 200:
                data = res.json()
                if isinstance(data, list) and len(data) > 0:
                    return data
        except Exception as e:
            print(f"⚠️ Error ticker 24hr {url}: {e}")
    return []


def procesar_tickers_espejo_binance(tickers, simbolos_activos, orden_binance=None):
    candidatas = []
    mapa_actual = {}
    orden_binance = orden_binance or {}

    for t in tickers:
        sym = t.get("symbol", "")
        if sym not in simbolos_activos or not sym.endswith("USDT"):
            continue
        base = sym[:-4]
        if not es_simbolo_valido(base):
            continue
        try:
            precio = float(t.get("lastPrice", 0))
            cambio_24h = float(t.get("priceChangePercent", 0))
            open_price = float(t.get("openPrice", 0))
            vol_usdt = float(t.get("quoteVolume", 0))
            high = float(t.get("highPrice", 0))
            low = float(t.get("lowPrice", 0))
            count_trades = int(t.get("count", 0) or 0)
            if precio <= 0 or count_trades <= 0:
                continue

            precio_base = calcular_precio_base_0(precio, cambio_24h, open_price)
            pos_rango = round(((precio - low) / (high - low)) * 100, 1) if high > low else 50.0
            info_ticker = {
                "symbol": sym,
                "ticker": base,
                "es_spot_puro": es_spot_puro_operativo(base),
                "precio_base": precio_base,
                "precio": precio,
                "cambio_24h": round(cambio_24h, 2),
                "vol_usdt": round(vol_usdt, 2),
                "high": high,
                "low": low,
                "pos_rango": pos_rango,
                "binance_idx": orden_binance.get(sym, 999999)
            }
            mapa_actual[sym] = info_ticker

            if cambio_24h > 0.0 and vol_usdt >= 25_000:
                candidatas.append(info_ticker)
        except (ValueError, TypeError):
            continue

    candidatas.sort(key=lambda x: (-x["cambio_24h"], x["binance_idx"], -x["vol_usdt"]))
    top_20_dia = candidatas[:20]

    for idx, item in enumerate(top_20_dia, start=1):
        item["rank"] = idx

    return top_20_dia, mapa_actual


def ejecutar_etapa_1_diaria(tickers, simbolos_activos, historial, orden_binance=None):
    ahora_dt = ahora_art()
    hoy_str = ahora_dt.strftime("%Y-%m-%d")
    ayer_str = (ahora_dt - timedelta(days=1)).strftime("%Y-%m-%d")

    top_20_dia, mapa_actual = procesar_tickers_espejo_binance(tickers, simbolos_activos, orden_binance)

    if ahora_dt.hour <= 2 and ayer_str not in historial["dias"]:
        historial["dias"][ayer_str] = [dict(x) for x in top_20_dia]

    historial["dias"][hoy_str] = top_20_dia
    historial["ultima_actualizacion"] = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    guardar_historial_ganadoras(historial)

    return top_20_dia[:10], mapa_actual


def ejecutar_etapa_2_semanal(historial, mapa_actual):
    hoy_dt = ahora_art().date()
    dias_dict = historial.get("dias", {})

    fechas_7d = []
    for f_str in sorted(dias_dict.keys()):
        f_dt = parsear_fecha_segura(f_str)
        if f_dt and 0 <= (hoy_dt - f_dt).days <= 7:
            fechas_7d.append(f_str)

    acumulado = {}
    for f_str in fechas_7d:
        for item in dias_dict.get(f_str, []):
            base = limpiar_ticker(item.get("ticker") or item.get("symbol"))
            if not es_simbolo_valido(base):
                continue
            sym = f"{base}USDT"
            if sym not in acumulado:
                acumulado[sym] = {
                    "symbol": sym,
                    "ticker": base,
                    "es_spot_puro": es_spot_puro_operativo(base),
                    "veces": 0,
                    "dias": [],
                    "gains": [],
                    "precio_pico": item["high"] if item.get("high") else item["precio"],
                    "ultimo_precio_win": item["precio"]
                }
            acumulado[sym]["veces"] += 1
            if f_str not in acumulado[sym]["dias"]:
                acumulado[sym]["dias"].append(f_str)
            acumulado[sym]["gains"].append(item["cambio_24h"])
            pico_cand = item["high"] if item.get("high") else item["precio"]
            if pico_cand > acumulado[sym]["precio_pico"]:
                acumulado[sym]["precio_pico"] = pico_cand
            acumulado[sym]["ultimo_precio_win"] = item["precio"]

    reinas_semanales = []
    segunda_ola = []

    for sym, info in acumulado.items():
        gain_max = round(max(info["gains"]), 2)
        gain_prom = round(sum(info["gains"]) / len(info["gains"]), 2)
        actual = mapa_actual.get(sym)
        precio_actual = actual["precio"] if actual else info["ultimo_precio_win"]
        cambio_hoy = actual["cambio_24h"] if actual else 0.0
        pos_rango_hoy = actual["pos_rango"] if actual else 50.0
        vol_hoy = actual["vol_usdt"] if actual else 0.0

        retroceso_desde_pico = 0.0
        if info["precio_pico"] > 0:
            retroceso_desde_pico = round(((precio_actual - info["precio_pico"]) / info["precio_pico"]) * 100, 2)

        resumen_coin = {
            "symbol": sym,
            "ticker": info["ticker"],
            "es_spot_puro": info["es_spot_puro"],
            "veces": info["veces"],
            "dias_str": ", ".join([d[5:] for d in info["dias"]]),
            "gain_max": gain_max,
            "gain_prom": gain_prom,
            "precio_pico": info["precio_pico"],
            "precio_actual": precio_actual,
            "cambio_hoy": cambio_hoy,
            "pos_rango_hoy": pos_rango_hoy,
            "retroceso_pct": retroceso_desde_pico,
            "vol_hoy": vol_hoy
        }
        reinas_semanales.append(resumen_coin)

        if (
            actual
            and info["es_spot_puro"]
            and vol_hoy >= 250_000
            and (-22.0 <= retroceso_desde_pico <= -6.0)
            and (pos_rango_hoy <= 38.0)
            and (-3.0 <= cambio_hoy <= 4.0)
        ):
            segunda_ola.append(resumen_coin)

    reinas_semanales.sort(key=lambda x: (x["veces"], x["gain_max"]), reverse=True)
    segunda_ola.sort(key=lambda x: (x["veces"], -x["pos_rango_hoy"]), reverse=True)

    return reinas_semanales[:10], segunda_ola[:5], len(fechas_7d)


def construir_top10_referencia_ganadoras(top_ia):
    out = []
    for idx, item in enumerate(top_ia[:10], start=1):
        en_top5 = idx <= 5
        if en_top5 and item["segunda_ola"]:
            etiqueta = "✅ PRIORIDAD"
        elif en_top5 and (item["veces_mes"] >= 2 or item["veces_semana"] >= 2):
            etiqueta = "🟢 VERDE"
        else:
            etiqueta = "👁️ SEGUIMIENTO"
        out.append({
            "rank": idx,
            "symbol": item["symbol"],
            "ticker": item["ticker"],
            "etiqueta": etiqueta,
            "veces_mes": item["veces_mes"],
            "veces_semana": item["veces_semana"],
            "cambio_hoy_pct": item["cambio_hoy_pct"],
            "retroceso_pico_pct": item["retroceso_pico_pct"],
            "estado_tactico": item["estado_tactico"],
            "nota": item["nota_ia"]
        })
    return out


def ejecutar_asistente_ia_ganadoras(historial, mapa_actual, reinas_semanales, segunda_ola, stats_verde, tabla_cruce=None):
    ahora_dt = ahora_art()
    anio_mes = (ahora_dt.year, ahora_dt.month)
    dias_dict = historial.get("dias", {})
    reg_verdes = historial.get("registro_verdes", {})

    acum_mes = {}
    dias_mes_count = 0
    for f_str in sorted(dias_dict.keys()):
        d = parsear_fecha_segura(f_str)
        if not d or (d.year, d.month) != anio_mes:
            continue
        dias_mes_count += 1
        for item in dias_dict.get(f_str, []):
            base = limpiar_ticker(item.get("ticker") or item.get("symbol"))
            if not es_simbolo_valido(base):
                continue
            sym = f"{base}USDT"
            if sym not in acum_mes:
                acum_mes[sym] = {
                    "symbol": sym,
                    "ticker": base,
                    "es_spot_puro": es_spot_puro_operativo(base),
                    "veces_mes": 0,
                    "dias_mes": [],
                    "gains": [],
                    "precio_pico_mes": item.get("high") or item.get("precio", 0.0)
                }
            acum_mes[sym]["veces_mes"] += 1
            acum_mes[sym]["dias_mes"].append(f_str[5:])
            acum_mes[sym]["gains"].append(float(item.get("cambio_24h", 0.0)))
            pico_c = float(item.get("high") or item.get("precio", 0.0))
            if pico_c > acum_mes[sym]["precio_pico_mes"]:
                acum_mes[sym]["precio_pico_mes"] = pico_c

    sem_map = {x["symbol"]: x for x in reinas_semanales if es_simbolo_valido(x.get("ticker"))}
    ola_set = {x["symbol"] for x in segunda_ola if es_simbolo_valido(x.get("ticker"))}

    candidatas_ia = []
    for sym, info in acum_mes.items():
        if not es_simbolo_valido(info["ticker"]):
            continue
        actual = mapa_actual.get(sym, {})
        p_act = float(actual.get("precio", 0.0))
        cambio_hoy = float(actual.get("cambio_24h", 0.0))
        pos_rango = float(actual.get("pos_rango", 50.0))
        vol_hoy = float(actual.get("vol_usdt", 0.0))
        pico = float(info["precio_pico_mes"] or p_act)
        retroceso = round(((p_act - pico) / pico) * 100, 2) if (pico > 0 and p_act > 0) else 0.0

        veces_sem = sem_map[sym]["veces"] if sym in sem_map else 0
        es_segunda_ola = sym in ola_set
        tiene_verde = sym in reg_verdes
        es_reincidente_efectiva = (info["veces_mes"] >= 2) or (veces_sem >= 3)

        score_base = info["veces_mes"] * 6 + veces_sem * 5 + (12 if es_segunda_ola else 0) + (5 if tiene_verde else 0)
        if retroceso < -35.0:
            score_base -= 10
        elif retroceso < -22.0:
            score_base -= 5
        if cambio_hoy >= UMBRAL_GANADORA_PCT or pos_rango >= 88.0:
            score_base -= 6
        if not info["es_spot_puro"]:
            score_base -= 8
        bonus_prioridad = max(0, min(35, score_base))

        if not info["es_spot_puro"]:
            estado_tactico = "FILTRO_NO_SPOT_PURO"
            accion_sugerida = "EXCLUIR_OPERATIVA_SPOT"
        elif es_segunda_ola:
            estado_tactico = "SEGUNDA_OLA_SOPORTE"
            accion_sugerida = "PRIORIDAD_COMPRA_RETROCESO"
        elif cambio_hoy >= UMBRAL_GANADORA_PCT or pos_rango >= 88.0:
            estado_tactico = "IMPULSO_EXTENDIDO"
            accion_sugerida = "NO_PERSEGUIR_ESPERAR_RETEST"
        elif retroceso < -22.0 and es_reincidente_efectiva:
            estado_tactico = "REINCIDENTE_RETROCESO_PROFUNDO"
            accion_sugerida = "VIGILAR_PISO_NO_APURAR"
        elif es_reincidente_efectiva and (-22.0 <= retroceso <= -4.0) and vol_hoy >= 250_000:
            estado_tactico = "REINCIDENTE_EN_DESCANSO"
            accion_sugerida = "VIGILAR_APOYO_SOPORTE"
        elif es_reincidente_efectiva:
            estado_tactico = "LIDER_REINCIDENTE_ACTIVO"
            accion_sugerida = "SEGUIMIENTO_CON_BONUS"
        else:
            estado_tactico = "GANADORA_PUNTUAL"
            accion_sugerida = "OBSERVAR_CONTINUIDAD"

        candidatas_ia.append({
            "symbol": sym,
            "ticker": info["ticker"],
            "es_spot_puro": info["es_spot_puro"],
            "veces_mes": info["veces_mes"],
            "veces_semana": veces_sem,
            "dias_mes": ", ".join(info["dias_mes"][-5:]),
            "gain_max_mes": round(max(info["gains"]), 2),
            "gain_max_mes_dec": round(max(info["gains"]) / 100.0, 4),
            "gain_prom_mes": round(sum(info["gains"]) / len(info["gains"]), 2),
            "precio_actual": p_act,
            "cambio_hoy_pct": cambio_hoy,
            "cambio_hoy_dec": round(cambio_hoy / 100.0, 4),
            "retroceso_pico_pct": retroceso,
            "retroceso_pico_dec": round(retroceso / 100.0, 4),
            "pos_rango_hoy": pos_rango,
            "vol_hoy_m": round(vol_hoy / 1_000_000, 2),
            "en_radar_verde": tiene_verde,
            "segunda_ola": es_segunda_ola,
            "es_reincidente_efectiva": es_reincidente_efectiva,
            "bonus_matriz": bonus_prioridad,
            "estado_tactico": estado_tactico,
            "accion_sugerida": accion_sugerida,
            "nota_ia": ""
        })

    candidatas_ia.sort(key=lambda x: (-x["bonus_matriz"], -x["veces_mes"], -x["gain_max_mes"]))
    top_ia = candidatas_ia[:25]
    sep_tickers = ", "

    etiqueta_dias = "1 día auditado" if dias_mes_count == 1 else f"{dias_mes_count} días auditados"
    lideres_txt = sep_tickers.join([c["ticker"] for c in top_ia if c["es_reincidente_efectiva"] and c["es_spot_puro"]][:6]) or "En formación"
    diagnostico_global = (
        f"Mes con {etiqueta_dias}. Líderes reincidentes Spot: {lideres_txt}. "
        f"Conversión Radar->Ganadora: {stats_verde.get('total_aciertos', 0)} aciertos "
        f"(demora aciertos: prom {stats_verde.get('demora_prom_dias', 'N/D')}d / mediana {stats_verde.get('demora_mediana_dias', 'N/D')}d / P75 {stats_verde.get('demora_p75_dias', 'N/D')}d)."
    )

    if GEMINI_API_KEY and genai is not None and top_ia:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            resumen_top = "\n".join([
                f"- {c['ticker']} ({'SPOT' if c['es_spot_puro'] else 'NO_SPOT'}): {c['veces_mes']}d en mes ({c['veces_semana']}d sem), máx +{c['gain_max_mes']}%, hoy {c['cambio_hoy_pct']:+.1f}%, retroceso pico {c['retroceso_pico_pct']:+.1f}%, estado {c['estado_tactico']}"
                for c in top_ia[:12]
            ])
            prompt = (
                "Sos el Asistente IA de la etapa MONEDAS GANADORAS en Binance Spot. "
                "Analizá estas monedas líderes del mes y devolvé SOLO un JSON válido con este formato exacto:\n"
                '{"diagnostico_global": "resumen ejecutivo de 2 oraciones sobre rotación y líderes", '
                '"notas_monedas": {"TICKER": "recomendación táctica concreta de 1 línea para el gestor semanal"}}\n\n'
                f"Datos reales:\n{resumen_top}"
            )
            for mod in MODELOS_GEMINI_GANADORAS:
                try:
                    resp = client.models.generate_content(model=mod, contents=prompt)
                    if resp and resp.text:
                        raw = resp.text.strip()
                        raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw).strip()
                        parsed = json.loads(raw)
                        if isinstance(parsed, dict):
                            if parsed.get("diagnostico_global"):
                                diagnostico_global = str(parsed["diagnostico_global"]).strip()
                            notas_map = parsed.get("notas_monedas") or {}
                            for c in top_ia:
                                if c["ticker"] in notas_map:
                                    c["nota_ia"] = str(notas_map[c["ticker"]]).strip()
                        break
                except Exception:
                    continue
        except Exception as e:
            print(f"⚠️ Asistente IA Ganadoras fallback determinístico: {e}")

    for c in top_ia:
        if not c["nota_ia"]:
            if not c["es_spot_puro"]:
                c["nota_ia"] = "Ticker con sufijo/estructura no Spot pura; excluir de entradas Spot USDT."
            elif c["segunda_ola"]:
                c["nota_ia"] = f"Ganadora en retroceso sano ({c['retroceso_pico_pct']:+.1f}%); apta para entrada escalonada en soporte."
            elif c["estado_tactico"] == "IMPULSO_EXTENDIDO":
                c["nota_ia"] = f"Subida extendida ({c['cambio_hoy_pct']:+.1f}%); no perseguir en techo, esperar apoyo."
            elif c["estado_tactico"] == "REINCIDENTE_RETROCESO_PROFUNDO":
                c["nota_ia"] = f"Retroceso profundo ({c['retroceso_pico_pct']:+.1f}%) desde máximo; vigilar piso y volumen antes de entrar."
            elif c["es_reincidente_efectiva"]:
                c["nota_ia"] = f"Reincidente ({c['veces_mes']}x mes / {c['veces_semana']}x sem, máx +{c['gain_max_mes']}%); sumar bonus en soporte."
            else:
                c["nota_ia"] = f"Aparición puntual (+{c['gain_max_mes']}%); validar volumen antes de operar."

    top10_referencia = construir_top10_referencia_ganadoras(top_ia)

    reporte_json = {
        "etapa": "MONEDAS_GANADORAS",
        "version": "V6.10",
        "actualizado_art": ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART"),
        "dias_mes_auditados": dias_mes_count,
        "diagnostico_global": diagnostico_global,
        "parametros_verde_ganadora": stats_verde,
        "lideres_reincidentes_mes": [c for c in top_ia if c["es_reincidente_efectiva"] and c["es_spot_puro"] and c["estado_tactico"] != "REINCIDENTE_RETROCESO_PROFUNDO"],
        "oportunidades_segunda_ola": [c for c in top_ia if c["segunda_ola"]],
        "top10_referencia_traders": top10_referencia,
        "ranking_asistente_ia": top_ia,
        "cruce_patrones_resumen": (tabla_cruce or [])[:40]
    }

    try:
        with open(REPORTE_IA_GANADORAS_FILE, "w", encoding="utf-8") as f:
            json.dump(reporte_json, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando {REPORTE_IA_GANADORAS_FILE}: {e}")

    return reporte_json


def ejecutar_etapa_3_auditoria_verde(historial, mapa_actual, reinas_semanales, segunda_ola, ref_pre_exp=None):
    if ref_pre_exp is None:
        ref_pre_exp = cargar_referencia_pre_explosion(historial)
    absorber_verdes_desde_pre_explosion(historial, mapa_actual, ref_pre_exp)
    reg = historial.get("registro_verdes", {})
    dias_dict = historial.get("dias", {})
    hoy_dt = ahora_art().date()
    hoy_str = hoy_dt.strftime("%Y-%m-%d")

    reg_depurado = {}
    for sym, info in reg.items():
        if not isinstance(info, dict):
            continue
        base_sym = limpiar_ticker(info.get("ticker") or sym)
        if not es_simbolo_valido(base_sym):
            continue
        f_verde_dt = parsear_fecha_segura(info.get("fecha_verde", ""))
        if not f_verde_dt:
            continue
        info["ticker"] = base_sym
        info["symbol"] = f"{base_sym}USDT"
        info["fecha_verde"] = f_verde_dt.strftime("%Y-%m-%d")
        reg_depurado[f"{base_sym}USDT"] = info

    historial["registro_verdes"] = reg_depurado
    reg = reg_depurado

    fechas_ordenadas = sorted(dias_dict.keys())
    aciertos = []
    pendientes = []

    for sym, info in reg.items():
        f_verde_str = info["fecha_verde"]
        f_verde_dt = parsear_fecha_segura(f_verde_str)

        if info.get("estado") != "ACIERTO":
            for f_win_str in fechas_ordenadas:
                if f_win_str < f_verde_str:
                    continue
                ganadoras_dia = dias_dict.get(f_win_str, [])
                match = next((g for g in ganadoras_dia if g["symbol"] == sym), None)
                if match:
                    f_win_dt = parsear_fecha_segura(f_win_str)
                    dias_demora = (f_win_dt - f_verde_dt).days
                    p_verde = float(info.get("precio_verde") or 0.0)
                    p_win = float(match.get("precio") or 0.0)
                    subida_real = round(((p_win - p_verde) / p_verde) * 100, 2) if p_verde > 0 else float(match.get("cambio_24h", 0.0))

                    info["estado"] = "ACIERTO"
                    info["fecha_ganadora"] = f_win_str
                    info["precio_ganadora"] = p_win
                    info["subida_real_pct"] = subida_real
                    info["subida_24h_dia_pct"] = float(match.get("cambio_24h", 0.0))
                    info["dias_demora"] = dias_demora
                    break

            if info.get("estado") != "ACIERTO":
                live_it = mapa_actual.get(sym, {})
                cambio_live = float(live_it.get("cambio_24h", 0.0))
                p_live = float(live_it.get("precio", 0.0))
                if cambio_live >= UMBRAL_GANADORA_PCT and p_live > 0:
                    p_verde = float(info.get("precio_verde") or 0.0)
                    subida_real = round(((p_live - p_verde) / p_verde) * 100, 2) if p_verde > 0 else cambio_live
                    info["estado"] = "ACIERTO"
                    info["fecha_ganadora"] = hoy_str
                    info["precio_ganadora"] = p_live
                    info["subida_real_pct"] = subida_real
                    info["subida_24h_dia_pct"] = cambio_live
                    info["dias_demora"] = max(0, (hoy_dt - f_verde_dt).days)

        if info.get("estado") == "ACIERTO":
            aciertos.append(info)
        else:
            dias_espera = max(0, (hoy_dt - f_verde_dt).days)
            info["dias_esperando"] = dias_espera
            if dias_espera > 10:
                info["estado"] = "EXPIRADA (>10d)"
            else:
                info["estado"] = "PENDIENTE"
            pendientes.append(info)

    guardar_historial_ganadoras(historial)

    expiradas_count = len([p for p in pendientes if p.get("estado") == "EXPIRADA (>10d)"])
    pendientes_activas_count = len([p for p in pendientes if p.get("estado") == "PENDIENTE"])
    total_auditadas = len(aciertos) + pendientes_activas_count + expiradas_count
    total_evaluadas = len(aciertos) + expiradas_count
    tasa_acierto_cerradas = round((len(aciertos) / total_evaluadas) * 100, 1) if total_evaluadas > 0 else 0.0
    conversion_global = round((len(aciertos) / max(1, total_auditadas)) * 100, 1)

    demoras_aciertos = [a["dias_demora"] for a in aciertos if a.get("dias_demora") is not None]
    subidas = [a["subida_24h_dia_pct"] for a in aciertos if a.get("subida_24h_dia_pct")]

    demora_prom_aciertos = round(sum(demoras_aciertos) / len(demoras_aciertos), 1) if demoras_aciertos else None
    demora_mediana_aciertos = _percentil_lineal(demoras_aciertos, 50)
    demora_p75_aciertos = _percentil_lineal(demoras_aciertos, 75)
    tramos_demora = resumir_tramos_demora(demoras_aciertos)
    subida_prom = round(sum(subidas) / len(subidas), 1) if subidas else 0.0

    stats = {
        "total_registradas": total_auditadas,
        "total_aciertos": len(aciertos),
        "total_pendientes": pendientes_activas_count,
        "total_expiradas": expiradas_count,
        "tasa_acierto_pct": tasa_acierto_cerradas,
        "conversion_global_pct": conversion_global,
        "demora_prom_dias": demora_prom_aciertos,
        "demora_mediana_dias": demora_mediana_aciertos,
        "demora_p75_dias": demora_p75_aciertos,
        "tramos_demora": tramos_demora,
        "subida_prom_pct": subida_prom
    }

    tabla_cruce = construir_tabla_cruce_y_patrones(historial, mapa_actual, ref_pre_exp)
    reporte_ia = ejecutar_asistente_ia_ganadoras(historial, mapa_actual, reinas_semanales, segunda_ola, stats, tabla_cruce)
    generar_excel_auditoria(aciertos, pendientes, stats, mapa_actual, historial, reporte_ia, tabla_cruce)
    return aciertos, pendientes, stats, reporte_ia


def construir_hoja_mensual_ganadoras(wb, anio, mes, dias_dict, reg_verdes):
    nombre_mes = MESES_ES[mes]
    titulo_hoja = f"{nombre_mes} {anio}"
    if titulo_hoja in wb.sheetnames:
        return wb[titulo_hoja]

    ws = wb.create_sheet(titulo_hoja)
    ws.views.sheetView[0].showGridLines = True

    fill_titulo = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    fill_dia_hdr = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    fill_res_hdr = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_col_hdr = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    fill_res_col = PatternFill(start_color="78350F", end_color="78350F", fill_type="solid")
    fill_verde = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")

    borde_suave = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    ws["A1"] = f"MONEDAS GANADORAS • {nombre_mes} {anio} (CIERRES DIARIOS: BASE 0% VS ACTUAL + RESUMEN SEMANAL)"
    ws["A1"].font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    ws["A1"].fill = fill_titulo
    ws.merge_cells("A1:AU1")
    ws.row_dimensions[1].height = 26

    fechas_mes = []
    for f_str in sorted(dias_dict.keys()):
        d = parsear_fecha_segura(f_str)
        if d and d.year == anio and d.month == mes:
            fechas_mes.append(d)

    semanas_map = {}
    for d in fechas_mes:
        lunes = d - timedelta(days=d.weekday())
        semanas_map.setdefault(lunes, {})[d.weekday()] = d

    fila_base = 3
    sub_hdrs = ["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]

    for lunes in sorted(semanas_map.keys()):
        max_filas_bloque = 20

        for w_idx in range(7):
            col_ini = 1 + (w_idx * 6)
            dia_dt = lunes + timedelta(days=w_idx)
            f_str = dia_dt.strftime("%Y-%m-%d")
            lista_dia = dias_dict.get(f_str, []) if dia_dt.month == mes else []

            ws.cell(fila_base, col_ini, dia_dt.day)
            ws.cell(fila_base, col_ini + 1, f"{MESES_ES[dia_dt.month]} - {DIAS_SEMANA_ES[w_idx]}")
            ws.merge_cells(start_row=fila_base, start_column=col_ini + 1, end_row=fila_base, end_column=col_ini + 4)

            for cc in range(col_ini, col_ini + 5):
                cell_h = ws.cell(fila_base, cc)
                cell_h.fill = fill_dia_hdr
                cell_h.font = Font(name="Arial", size=9.5, bold=True, color="0F172A")
                cell_h.border = borde_suave
                cell_h.alignment = Alignment(horizontal="center" if cc == col_ini else "left", vertical="center")

            for off, h_txt in enumerate(sub_hdrs):
                ch = ws.cell(fila_base + 1, col_ini + off, h_txt)
                ch.fill = fill_col_hdr
                ch.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")
                ch.alignment = Alignment(horizontal="center", vertical="center")
                ch.border = borde_suave

            for r_off in range(max_filas_bloque):
                fila_actual = fila_base + 2 + r_off
                if r_off < len(lista_dia):
                    item = lista_dia[r_off]
                    sym = item.get("symbol", "")
                    es_verde = sym in reg_verdes
                    p_act = float(item.get("precio", 0.0))
                    gain_pct = float(item.get("cambio_24h", 0.0))
                    p_base = calcular_precio_base_0(p_act, gain_pct, item.get("precio_base", 0.0))

                    c1 = ws.cell(fila_actual, col_ini, item.get("rank", r_off + 1))
                    c2 = ws.cell(fila_actual, col_ini + 1, item.get("ticker", ""))
                    c3 = ws.cell(fila_actual, col_ini + 2, p_base)
                    c4 = ws.cell(fila_actual, col_ini + 3, p_act)
                    c5 = ws.cell(fila_actual, col_ini + 4, round(gain_pct / 100.0, 4))

                    c1.alignment = Alignment(horizontal="center")
                    c2.alignment = Alignment(horizontal="left")
                    c3.alignment = Alignment(horizontal="right")
                    c4.alignment = Alignment(horizontal="right")
                    c5.alignment = Alignment(horizontal="right")
                    c5.number_format = "0.0%"

                    for cx in (c1, c2, c3, c4, c5):
                        cx.font = Font(name="Arial", size=9, bold=es_verde)
                        cx.border = borde_suave
                        if es_verde:
                            cx.fill = fill_verde
                else:
                    for off in range(5):
                        ce = ws.cell(fila_actual, col_ini + off, "")
                        ce.border = borde_suave

        col_res = 1 + (7 * 6)
        ws.cell(fila_base, col_res, "RESUMEN SEMANAL")
        ws.merge_cells(start_row=fila_base, start_column=col_res, end_row=fila_base, end_column=col_res + 4)
        for cc in range(col_res, col_res + 5):
            cr = ws.cell(fila_base, cc)
            cr.fill = fill_res_hdr
            cr.font = Font(name="Arial", size=9.5, bold=True, color="78350F")
            cr.alignment = Alignment(horizontal="center", vertical="center")
            cr.border = borde_suave

        for off, h_txt in enumerate(sub_hdrs):
            ch = ws.cell(fila_base + 1, col_res + off, h_txt)
            ch.fill = fill_res_col
            ch.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")
            ch.alignment = Alignment(horizontal="center", vertical="center")
            ch.border = borde_suave

        consolidado_sem = {}
        for w_idx in range(7):
            dia_dt = lunes + timedelta(days=w_idx)
            if dia_dt.month != mes:
                continue
            f_str = dia_dt.strftime("%Y-%m-%d")
            for item in dias_dict.get(f_str, []):
                sym = item.get("symbol", "")
                gain = float(item.get("cambio_24h", 0.0))
                p_act = float(item.get("precio", 0.0))
                p_base = calcular_precio_base_0(p_act, gain, item.get("precio_base", 0.0))
                if sym not in consolidado_sem or gain > consolidado_sem[sym]["gain"]:
                    consolidado_sem[sym] = {
                        "symbol": sym,
                        "ticker": item.get("ticker", ""),
                        "precio_base": p_base,
                        "precio": p_act,
                        "gain": gain
                    }

        ranking_sem = sorted(consolidado_sem.values(), key=lambda x: x["gain"], reverse=True)[:max_filas_bloque]
        for r_off in range(max_filas_bloque):
            fila_actual = fila_base + 2 + r_off
            if r_off < len(ranking_sem):
                it = ranking_sem[r_off]
                es_verde = it["symbol"] in reg_verdes
                c1 = ws.cell(fila_actual, col_res, r_off + 1)
                c2 = ws.cell(fila_actual, col_res + 1, it["ticker"])
                c3 = ws.cell(fila_actual, col_res + 2, it["precio_base"])
                c4 = ws.cell(fila_actual, col_res + 3, it["precio"])
                c5 = ws.cell(fila_actual, col_res + 4, round(it["gain"] / 100.0, 4))

                c1.alignment = Alignment(horizontal="center")
                c2.alignment = Alignment(horizontal="left")
                c3.alignment = Alignment(horizontal="right")
                c4.alignment = Alignment(horizontal="right")
                c5.alignment = Alignment(horizontal="right")
                c5.number_format = "0.0%"

                for cx in (c1, c2, c3, c4, c5):
                    cx.font = Font(name="Arial", size=9, bold=es_verde)
                    cx.border = borde_suave
                    if es_verde:
                        cx.fill = fill_verde
            else:
                for off in range(5):
                    ce = ws.cell(fila_actual, col_res + off, "")
                    ce.border = borde_suave

        ws.row_dimensions[fila_base].height = 20
        ws.row_dimensions[fila_base + 1].height = 19
        fila_base += max_filas_bloque + 4

    for b_idx in range(8):
        c_start = 1 + (b_idx * 6)
        ws.column_dimensions[openpyxl.utils.get_column_letter(c_start)].width = 4.5
        ws.column_dimensions[openpyxl.utils.get_column_letter(c_start + 1)].width = 11.5
        ws.column_dimensions[openpyxl.utils.get_column_letter(c_start + 2)].width = 11.0
        ws.column_dimensions[openpyxl.utils.get_column_letter(c_start + 3)].width = 11.0
        ws.column_dimensions[openpyxl.utils.get_column_letter(c_start + 4)].width = 9.5
        if b_idx < 7:
            ws.column_dimensions[openpyxl.utils.get_column_letter(c_start + 5)].width = 2.5

    return ws


def _recrear_hoja_limpia(wb, nombre_hoja):
    if nombre_hoja in wb.sheetnames:
        del wb[nombre_hoja]
    ws = wb.create_sheet(nombre_hoja)
    ws.views.sheetView[0].showGridLines = True
    return ws


def construir_hoja_comparativa_mensual(wb, dias_dict):
    ws = _recrear_hoja_limpia(wb, "COMPARATIVA_MENSUAL")

    header_fill = PatternFill(start_color="0B132B", end_color="0B132B", fill_type="solid")
    sub_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    ws["A1"] = "RESUMEN COMPARATIVO POR MES • CIERRES DIARIOS GANADORAS"
    ws["A1"].font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    ws["A1"].fill = header_fill
    ws.merge_cells("A1:H1")
    ws.row_dimensions[1].height = 26

    headers = [
        "MES", "DÍAS AUDITADOS", "REGISTROS TOTALES", "MONEDAS ÚNICAS",
        "SPOT PURO / NO SPOT", "PROMEDIO SUBIDA %", "MEDIANA SUBIDA %", "MÁXIMA SUBIDA %"
    ]
    ws.append([])
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        c = ws.cell(3, col_idx)
        c.font = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
        c.fill = sub_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    por_mes = {}
    for f_str in sorted(dias_dict.keys()):
        d = parsear_fecha_segura(f_str)
        if not d:
            continue
        key = (d.year, d.month)
        bucket = por_mes.setdefault(key, {"dias": set(), "items": []})
        bucket["dias"].add(f_str)
        bucket["items"].extend(dias_dict.get(f_str, []))

    r_cursor = 4
    for (anio, mes) in sorted(por_mes.keys()):
        b = por_mes[(anio, mes)]
        items = b["items"]
        gains = [float(x.get("cambio_24h", 0.0)) for x in items]
        unicas = {limpiar_ticker(x.get("ticker") or x.get("symbol")) for x in items if limpiar_ticker(x.get("ticker") or x.get("symbol"))}
        spot_puro = sum(1 for x in items if es_spot_puro_operativo(x.get("ticker") or x.get("symbol")))
        no_spot = len(items) - spot_puro
        prom_g = round(sum(gains) / len(gains), 2) if gains else 0.0
        med_g = _percentil_lineal(gains, 50) or 0.0
        max_g = round(max(gains), 2) if gains else 0.0

        vals = [
            f"{MESES_ES[mes]} {anio}",
            len(b["dias"]),
            len(items),
            len(unicas),
            f"{spot_puro} / {no_spot}",
            prom_g,
            med_g,
            max_g
        ]
        ws.append(vals)
        for c_i in range(1, len(headers) + 1):
            cell = ws.cell(r_cursor, c_i)
            cell.border = thin_border
            cell.font = Font(name="Arial", size=9.5, bold=(c_i == 1))
        r_cursor += 1

    widths = [20, 16, 18, 16, 20, 18, 18, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w


def generar_excel_auditoria(aciertos, pendientes, stats, mapa_actual, historial, reporte_ia, tabla_cruce=None):
    ruta_unif = resolver_archivo_unificado()
    if ruta_unif and os.path.exists(ruta_unif):
        wb = openpyxl.load_workbook(ruta_unif)
    else:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

    header_fill = PatternFill(start_color="0B132B", end_color="0B132B", fill_type="solid")
    sub_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    gold_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    green_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    blue_soft_fill = PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid")
    warn_fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    dias_dict = historial.get("dias", {})
    reg_verdes = historial.get("registro_verdes", {})

    meses_presentes = set()
    for f_str in dias_dict.keys():
        d = parsear_fecha_segura(f_str)
        if d:
            meses_presentes.add((d.year, d.month))

    if not meses_presentes:
        hoy = ahora_art().date()
        meses_presentes.add((hoy.year, hoy.month))

    # Solo crea la pestaña mensual si aún no existe en el archivo unificado
    for anio, mes in sorted(meses_presentes):
        construir_hoja_mensual_ganadoras(wb, anio, mes, dias_dict, reg_verdes)

    construir_hoja_comparativa_mensual(wb, dias_dict)

    ws_ia = _recrear_hoja_limpia(wb, "ASISTENTE_IA_GANADORAS")
    ws_ia["A1"] = "ASISTENTE IA • ETAPA MONEDAS GANADORAS (REINCIDENCIA MENSUAL + SEGUNDA OLA + REPORTE MATRIZ)"
    ws_ia["A1"].font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    ws_ia["A1"].fill = header_fill
    ws_ia.merge_cells("A1:L1")
    ws_ia.row_dimensions[1].height = 28

    ws_ia["A2"] = f"Diagnóstico Global IA ({reporte_ia.get('actualizado_art', '')}): {reporte_ia.get('diagnostico_global', '')}"
    ws_ia["A2"].font = Font(name="Arial", size=10, bold=True, color="0F172A")
    ws_ia["A2"].fill = gold_fill
    ws_ia["A2"].alignment = Alignment(wrap_text=True, vertical="center")
    ws_ia.merge_cells("A2:L2")
    ws_ia.row_dimensions[2].height = 34

    headers_ia = [
        "MONEDA", "TIPO", "VECES MES", "VECES SEM", "MÁX MES %", "ACTUAL $",
        "HOY %", "RETROCESO PICO %", "PUNTAJE MATRIZ", "ESTADO TÁCTICO",
        "ACCIÓN SUGERIDA", "DICTAMEN ASISTENTE IA"
    ]
    ws_ia.append([])
    ws_ia.append(headers_ia)
    ws_ia.row_dimensions[4].height = 24
    for col_idx in range(1, len(headers_ia) + 1):
        cell = ws_ia.cell(4, col_idx)
        cell.font = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
        cell.fill = sub_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    for r_idx, c in enumerate(reporte_ia.get("ranking_asistente_ia", []), start=5):
        row_vals = [
            c["ticker"],
            "SPOT_PURO" if c.get("es_spot_puro") else "NO_SPOT",
            c["veces_mes"],
            c["veces_semana"],
            c["gain_max_mes_dec"],
            c["precio_actual"],
            c["cambio_hoy_dec"],
            c["retroceso_pico_dec"],
            c["bonus_matriz"],
            c["estado_tactico"],
            c["accion_sugerida"],
            c["nota_ia"]
        ]
        ws_ia.append(row_vals)
        ws_ia.row_dimensions[r_idx].height = 22
        for col_i in range(1, len(headers_ia) + 1):
            cell = ws_ia.cell(r_idx, col_i)
            cell.border = thin_border
            cell.font = Font(name="Arial", size=9.5, bold=(c["es_reincidente_efectiva"] or c["segunda_ola"]))
            if col_i in (5, 7, 8):
                cell.number_format = "0.0%"
            if not c.get("es_spot_puro"):
                cell.fill = gold_fill
            elif c["segunda_ola"]:
                cell.fill = green_fill
            elif c["estado_tactico"] == "REINCIDENTE_RETROCESO_PROFUNDO":
                cell.fill = warn_fill
            elif c["es_reincidente_efectiva"]:
                cell.fill = blue_soft_fill

    widths_ia = [12, 12, 11, 11, 12, 14, 10, 17, 15, 30, 26, 58]
    for i, w in enumerate(widths_ia, start=1):
        ws_ia.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws_res = _recrear_hoja_limpia(wb, "PARAMETROS_RADAR")
    ws_res["A1"] = "AUDITORÍA REALIDAD: RADAR PRE-EXPLOSIÓN -> MONEDA GANADORA"
    ws_res["A1"].font = Font(name="Arial", size=13, bold=True, color="FFFFFF")
    ws_res["A1"].fill = header_fill
    ws_res.merge_cells("A1:C1")
    ws_res.row_dimensions[1].height = 28

    ws_res["A2"] = f"Actualizado: {ahora_art().strftime('%Y-%m-%d %H:%M ART')}"
    ws_res["A2"].font = Font(name="Arial", size=9, italic=True, color="475569")

    tramos = stats.get("tramos_demora") or {}
    tramos_txt = f"0-10d: {tramos.get('0-10d', 0)} | 11-25d: {tramos.get('11-25d', 0)} | 26-45d: {tramos.get('26-45d', 0)} | >45d: {tramos.get('>45d', 0)}"

    kpis = [
        ("Parámetro Evaluado", "Valor Real", "Interpretación Táctica"),
        ("Total Monedas Detectadas en Radar", stats["total_registradas"], "Universo auditado desde Cazador Táctico & Pre-Explosión"),
        ("Aciertos Confirmados (Llegaron a Ganadoras)", stats["total_aciertos"], "Monedas que entraron al Top Ganadoras o superaron +15%"),
        ("En Seguimiento Activo (<= 10 días)", stats["total_pendientes"], "Aún dentro de la ventana de maduración"),
        ("Expiradas (> 10 días sin ganar)", stats.get("total_expiradas", 0), "Señales cerradas fuera de ventana de 10d"),
        ("Efectividad sobre Señales Cerradas", f"{stats['tasa_acierto_pct']}%", "Aciertos / (Aciertos + Expiradas >10d)"),
        ("Conversión Real sobre Universo Total", f"{stats.get('conversion_global_pct', 0.0)}%", "Aciertos / Total Monedas Auditadas"),
        ("TIEMPO PROMEDIO DE DEMORA (Aciertos)", f"{stats['demora_prom_dias']} días" if stats["demora_prom_dias"] is not None else "En acumulación", "Calculado exclusivamente sobre ACIERTO confirmados"),
        ("MEDIANA DE DEMORA (Aciertos)", f"{stats['demora_mediana_dias']} días" if stats["demora_mediana_dias"] is not None else "En acumulación", "Tiempo típico (P50) en ACIERTO confirmados"),
        ("PERCENTIL 75 DE DEMORA (Aciertos)", f"{stats.get('demora_p75_dias')} días" if stats.get("demora_p75_dias") is not None else "En acumulación", "Ventana cubierta en el 75% de los aciertos"),
        ("DISTRIBUCIÓN DE DEMORA POR TRAMOS", tramos_txt, "Conteo de aciertos según días desde radar hasta ganadora"),
        ("Subida Promedio al Convertirse en Ganadora", f"+{stats['subida_prom_pct']}%", "Rendimiento promedio en el día de explosión")
    ]

    for idx, (k, v, desc) in enumerate(kpis, start=4):
        c1, c2, c3 = ws_res.cell(idx, 1, k), ws_res.cell(idx, 2, v), ws_res.cell(idx, 3, desc)
        for c in (c1, c2, c3):
            c.border = thin_border
            c.font = Font(name="Arial", size=10, bold=(idx in (4, 8, 9, 10)))
            if idx == 4:
                c.fill = sub_fill
                c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            elif idx in (8, 9, 10):
                c.fill = gold_fill

    ws_res.column_dimensions["A"].width = 48
    ws_res.column_dimensions["B"].width = 36
    ws_res.column_dimensions["C"].width = 52

    ws_det = _recrear_hoja_limpia(wb, "DETALLE_OPERACIONES")
    headers_det = [
        "MONEDA", "TIPO", "CATEGORÍA", "FECHA RADAR", "PRECIO RADAR",
        "ESTADO", "FECHA GANADORA", "PRECIO GANADORA",
        "SUBIDA DESDE RADAR %", "RESULTADO DESDE RADAR",
        "SUBIDA DÍA GANADORA %", "DÍAS DEMORA (ACIERTO)", "DÍAS ESPERA (PEND/EXP)"
    ]
    ws_det.append(headers_det)
    ws_det.row_dimensions[1].height = 24
    for col_idx in range(1, len(headers_det) + 1):
        cell = ws_det.cell(1, col_idx)
        cell.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    todas = sorted(aciertos, key=lambda x: x.get("fecha_ganadora", ""), reverse=True) + sorted(pendientes, key=lambda x: x.get("fecha_verde", ""), reverse=True)
    for r_idx, item in enumerate(todas, start=2):
        es_acierto = (item.get("estado") == "ACIERTO")
        actual_p = mapa_actual.get(item["symbol"], {}).get("precio", 0.0)
        p_verde = float(item.get("precio_verde") or 0.0)
        var_actual = round(((actual_p - p_verde) / p_verde) * 100, 2) if (p_verde > 0 and actual_p > 0) else 0.0
        sub_radar_val = item.get("subida_real_pct") if es_acierto else var_actual

        if es_acierto:
            res_radar_txt = "GANANCIA DESDE RADAR" if float(sub_radar_val or 0.0) >= 0 else "REBOTE TRAS CAÍDA"
        else:
            res_radar_txt = "EN SEGUIMIENTO" if item.get("estado") == "PENDIENTE" else "FUERA DE VENTANA"

        row_vals = [
            item.get("ticker"),
            "SPOT_PURO" if es_spot_puro_operativo(item.get("ticker")) else "NO_SPOT",
            item.get("sem_ini") or ("🏆 TOP ORO" if item.get("es_oro") else "🟢 VERDE"),
            item.get("fecha_verde"),
            p_verde,
            item.get("estado"),
            item.get("fecha_ganadora") if es_acierto else f"Esperando ({item.get('dias_esperando', 0)}d)",
            item.get("precio_ganadora") if es_acierto else actual_p,
            sub_radar_val,
            res_radar_txt,
            item.get("subida_24h_dia_pct") if es_acierto else 0.0,
            item.get("dias_demora") if es_acierto else "",
            "" if es_acierto else item.get("dias_esperando", 0)
        ]
        ws_det.append(row_vals)
        for c_i in range(1, len(headers_det) + 1):
            cell = ws_det.cell(r_idx, c_i)
            cell.border = thin_border
            cell.font = Font(name="Arial", size=9.5)
            if es_acierto:
                cell.fill = green_fill

    widths_det = [14, 12, 16, 15, 16, 19, 20, 18, 22, 24, 23, 22, 22]
    for i, w in enumerate(widths_det, start=1):
        ws_det.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    if tabla_cruce:
        ws_cp = _recrear_hoja_limpia(wb, "CRUCE_Y_PATRONES")
        ws_cp["A1"] = "CRUCE GANADORAS VS PRE-EXPLOSIÓN • PRECIOS BASE/MÍN/MÁX, LATERALIZACIÓN Y ANTICIPACIÓN"
        ws_cp["A1"].font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
        ws_cp["A1"].fill = header_fill
        ws_cp.merge_cells("A1:P1")
        ws_cp.row_dimensions[1].height = 26

        headers_cp = [
            "MONEDA", "TIPO", "VECES WIN", "1ª WIN", "ÚLT. WIN",
            "$ BASE", "$ MÍNIMO", "$ MÁXIMO", "$ ACTUAL",
            "POS. RANGO", "ESTADO ESTRUCTURA", "EN RADAR PRE-EXP",
            "1ª FECHA RADAR", "ANTICIPACIÓN", "SECUENCIA COLORES", "PROB. REBOTE"
        ]
        ws_cp.append([])
        ws_cp.append(headers_cp)
        ws_cp.row_dimensions[3].height = 24
        for col_idx in range(1, len(headers_cp) + 1):
            cell = ws_cp.cell(3, col_idx)
            cell.font = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
            cell.fill = sub_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        for r_idx, row_cp in enumerate(tabla_cruce, start=4):
            vals_cp = [
                row_cp["moneda"], "SPOT_PURO" if row_cp.get("es_spot_puro") else "NO_SPOT",
                row_cp["veces"], row_cp["primera_fecha"], row_cp["ultima_fecha"],
                row_cp["base"], row_cp["min"], row_cp["max"], row_cp["actual"],
                row_cp["pos_rango"], row_cp["estado_lat"], row_cp["en_radar"],
                row_cp["fecha_radar"], row_cp["anticipacion"], row_cp["secuencia"], row_cp["prob_rebote"]
            ]
            ws_cp.append(vals_cp)
            for c_i in range(1, len(headers_cp) + 1):
                cell = ws_cp.cell(r_idx, c_i)
                cell.border = thin_border
                cell.font = Font(name="Arial", size=9)
                if c_i == 10:
                    cell.number_format = "0.0%"
                if not row_cp.get("es_spot_puro"):
                    cell.fill = gold_fill
                elif "LATERALIZANDO" in str(row_cp["estado_lat"]):
                    cell.fill = green_fill
                elif row_cp["en_radar"].startswith("✅"):
                    cell.fill = blue_soft_fill

        widths_cp = [12, 12, 11, 13, 13, 13, 13, 13, 13, 12, 28, 17, 15, 15, 34, 13]
        for i, w in enumerate(widths_cp, start=1):
            ws_cp.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    wb.save(ruta_unif)


def generar_grafico_diario(top_10, fecha_str, filename="ganadoras_24h.png"):
    if not top_10:
        return None
    tickers = [x["ticker"] for x in top_10][::-1]
    gains = [x["cambio_24h"] for x in top_10][::-1]
    colores = ["#00e676" if g >= 15 else ("#29b6f6" if g >= 8 else "#ffd600") for g in gains]

    fig, ax = plt.subplots(figsize=(8.5, 4.6), facecolor="#0b132b")
    ax.set_facecolor("#0b132b")

    bars = ax.barh(tickers, gains, color=colores, height=0.58, zorder=3)
    ax.grid(True, axis="x", color="#1e293b", linestyle="--", linewidth=0.8, zorder=1)
    ax.set_axisbelow(True)

    max_g = max(gains) if gains else 10
    ax.set_xlim(0, max_g * 1.25)

    for spine in ["top", "right", "bottom"]:
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color("#334155")

    ax.tick_params(axis="y", colors="white", labelsize=9.5)
    ax.tick_params(axis="x", colors="#94a3b8", labelsize=8.5)

    for bar, g in zip(bars, gains):
        w = bar.get_width()
        y = bar.get_y() + bar.get_height() / 2.0
        ax.text(w + (max_g * 0.02), y, f"+{g:.1f}%", va="center", ha="left", color="white", fontweight="bold", fontsize=9)

    plt.title("TOP 10 MONEDAS GANADORAS (24H) • ESPEJO BINANCE SPOT", loc="left", color="#00e676", fontsize=11, fontweight="bold", pad=14)
    ax.text(0.0, 1.02, f"Lectura en vivo: {fecha_str} | Spot USDT Activo", transform=ax.transAxes, color="#94a3b8", fontsize=8)

    plt.tight_layout()
    plt.savefig(filename, dpi=300, facecolor=fig.get_facecolor(), edgecolor="none")
    plt.close()
    return filename


def generar_grafico_semanal(reinas, dias_count, filename="ganadoras_semanal.png"):
    if not reinas:
        return None
    top_8 = reinas[:8][::-1]
    labels = [f"{x['ticker']} ({x['veces']}d)" for x in top_8]
    max_gains = [x["gain_max"] for x in top_8]
    colores = ["#ffd700" if x["veces"] >= 3 else ("#00e676" if x["veces"] == 2 else "#38bdf8") for x in top_8]

    fig, ax = plt.subplots(figsize=(8.5, 4.5), facecolor="#0b132b")
    ax.set_facecolor("#0b132b")

    bars = ax.barh(labels, max_gains, color=colores, height=0.56, zorder=3)
    ax.grid(True, axis="x", color="#1e293b", linestyle="--", linewidth=0.8, zorder=1)
    ax.set_axisbelow(True)

    max_v = max(max_gains) if max_gains else 10
    ax.set_xlim(0, max_v * 1.28)

    for spine in ["top", "right", "bottom"]:
        ax.spines[spine].set_visible(False)
    ax.spines["left"].set_color("#334155")

    ax.tick_params(axis="y", colors="white", labelsize=9.5)
    ax.tick_params(axis="x", colors="#94a3b8", labelsize=8.5)

    for bar, item in zip(bars, top_8):
        w = bar.get_width()
        y = bar.get_y() + bar.get_height() / 2.0
        ax.text(
            w + (max_v * 0.02),
            y,
            f"Máx +{item['gain_max']:.1f}% | {item['veces']}x",
            va="center",
            ha="left",
            color="white",
            fontweight="bold",
            fontsize=8.5
        )

    plt.title(f"CONSOLIDADO SEMANAL GANADORAS ({dias_count} DÍAS)", loc="left", color="#ffd700", fontsize=11, fontweight="bold", pad=14)
    ax.text(0.0, 1.02, "Dorado = 3+ días en Top | Verde = 2 días | Celeste = 1 día", transform=ax.transAxes, color="#94a3b8", fontsize=8)

    plt.tight_layout()
    plt.savefig(filename, dpi=300, facecolor=fig.get_facecolor(), edgecolor="none")
    plt.close()
    return filename


def generar_dictamen_ia(modo, lista_items, reporte_ia=None):
    if not lista_items:
        return ""
    if isinstance(reporte_ia, dict) and reporte_ia.get("diagnostico_global"):
        return str(reporte_ia["diagnostico_global"]).strip()
    if not GEMINI_API_KEY or genai is None:
        if modo == "DIARIO":
            return "Lectura 24h: lideran las altcoins con mayor entrada de volumen Spot; vigilar retrocesos limpios en las próximas 48-72h."
        return "Lectura Semanal: las monedas recurrentes concentran la rotación de liquidez Spot; buscar entradas en piso tras corrección."

    client = genai.Client(api_key=GEMINI_API_KEY)
    if modo == "DIARIO":
        resumen = "\n".join([f"- #{x['rank']} {x['ticker']}: +{x['cambio_24h']}% (Vol: ${x['vol_usdt']/1e6:.1f}M)" for x in lista_items[:6]])
        prompt = f"Analista Spot Binance. Dá un dictamen breve (máximo 2 líneas) sobre las Top Ganadoras 24h de hoy:\n{resumen}"
    else:
        resumen = "\n".join([f"- {x['ticker']}: {x['veces']} días ganando, pico +{x['gain_max']}%, retroceso actual {x['retroceso_pct']}%" for x in lista_items[:6]])
        prompt = f"Analista Spot Binance. Dá un dictamen breve (máximo 2 líneas) sobre las ganadoras recurrentes de la semana y oportunidades de rebote:\n{resumen}"

    for mod in MODELOS_GEMINI_GANADORAS:
        try:
            resp = client.models.generate_content(model=mod, contents=prompt)
            if resp and resp.text:
                return resp.text.strip()
        except Exception:
            continue
    return "Lectura Spot: foco en continuidad de volumen y retrocesos ordenados hacia soportes."


def enviar_telegram_foto(image_path, caption_text):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto"
    payload = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption_text[:1020], "parse_mode": "HTML"}
    if TELEGRAM_TOPIC_ID.isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        with open(image_path, "rb") as photo:
            res = requests.post(url, data=payload, files={"photo": photo}, timeout=45).json()
            if not res.get("ok") and "thread not found" in str(res.get("description", "")).lower():
                payload.pop("message_thread_id", None)
                photo.seek(0)
                requests.post(url, data=payload, files={"photo": photo}, timeout=45)
    except Exception as e:
        print(f"❌ Error enviando foto Telegram: {e}")


def enviar_telegram_documento(doc_path, caption_text):
    ruta_real = buscar_archivo_repo(doc_path) or doc_path
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(ruta_real):
        return False
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    payload = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption_text[:1020], "parse_mode": "HTML"}
    if TELEGRAM_TOPIC_ID.isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        with open(ruta_real, "rb") as doc:
            res = requests.post(url, data=payload, files={"document": doc}, timeout=45).json()
            if not res.get("ok") and "thread not found" in str(res.get("description", "")).lower():
                payload.pop("message_thread_id", None)
                doc.seek(0)
                res = requests.post(url, data=payload, files={"document": doc}, timeout=45).json()
            if not res.get("ok"):
                print(f"⚠️ Telegram sendDocument respondió ok=False: {res}")
            return bool(res.get("ok"))
    except Exception as e:
        print(f"❌ Error enviando documento Telegram: {e}")
        return False


def _dividir_mensaje_telegram(texto, max_len=3800):
    texto = texto.strip()
    if len(texto) <= max_len:
        return [texto]
    partes = []
    actual = ""
    for bloque in texto.split("\n\n"):
        cand = f"{actual}\n\n{bloque}".strip() if actual else bloque
        if len(cand) <= max_len:
            actual = cand
        else:
            if actual:
                partes.append(actual)
            if len(bloque) <= max_len:
                actual = bloque
            else:
                for linea in bloque.splitlines():
                    cand_l = f"{actual}\n{linea}".strip() if actual else linea
                    if len(cand_l) <= max_len:
                        actual = cand_l
                    else:
                        if actual:
                            partes.append(actual)
                        actual = linea[:max_len]
    if actual:
        partes.append(actual)
    return partes


def enviar_texto_telegram(texto):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not texto:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None

    for parte in _dividir_mensaje_telegram(texto, max_len=3800):
        payload = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": parte,
            "parse_mode": "HTML",
            "disable_web_page_preview": True
        }
        if tid:
            payload["message_thread_id"] = tid
        try:
            res = requests.post(url, json=payload, timeout=30).json()
            if not res.get("ok"):
                desc = str(res.get("description", "")).lower()
                if "thread not found" in desc:
                    payload.pop("message_thread_id", None)
                    res = requests.post(url, json=payload, timeout=30).json()
                if not res.get("ok"):
                    payload.pop("parse_mode", None)
                    requests.post(url, json=payload, timeout=30)
            time.sleep(0.2)
        except Exception as e:
            print(f"⚠️ Error enviando texto Telegram: {e}")


def publicar_reporte_diario(top_10, total_dias_guardados, reporte_ia):
    fecha_str = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    if not top_10:
        enviar_texto_telegram(f"🏆 <b>MONEDAS GANADORAS (24H)</b>\n📅 <code>{fecha_str}</code>\n\n⏳ <i>Sin monedas en positivo hoy.</i>")
        return

    fname = generar_grafico_diario(top_10, fecha_str)
    dictamen = generar_dictamen_ia("DIARIO", top_10, reporte_ia)

    caption = (
        f"🏆 <b>ETAPA 3 • MONEDAS GANADORAS (24H)</b>\n"
        f"📅 <code>{fecha_str}</code>\n"
        f"💾 <i>Base acumulada: {total_dias_guardados} días registrados</i>"
    )
    if fname:
        enviar_telegram_foto(fname, caption)
        time.sleep(0.3)

    reinc_mes = [c["ticker"] for c in reporte_ia.get("lideres_reincidentes_mes", [])[:5]]
    reinc_txt = f"🔁 <b>Líderes reincidentes:</b> <code>{', '.join(reinc_mes)}</code>\n" if reinc_mes else ""

    cuerpo = f"💡 <i>{html.escape(dictamen)}</i>\n{reinc_txt}\n"
    for item in top_10:
        sim = item["ticker"]
        precio_str = formatear_precio(item["precio"])
        vol_m = item["vol_usdt"] / 1_000_000
        uid = int(time.time() * 1000) + random.randint(1, 9999)
        url_ia = f"{BASE_URL_NETLIFY}/?coin={sim}&price={item['precio']}&change={item['cambio_24h']}&high={item['high']}&low={item['low']}&v={sim}_{uid}"
        url_trade = f"https://www.binance.com/es/trade/{sim}_USDT"

        medalla = "🥇" if item["rank"] == 1 else ("🥈" if item["rank"] == 2 else ("🥉" if item["rank"] == 3 else f"#{item['rank']}"))
        cuerpo += (
            f"{medalla} <b>{sim}</b> (<b>+{item['cambio_24h']:.2f}%</b>) | <code>{precio_str}</code> | Vol: ${vol_m:.1f}M\n"
            f"   └ <a href=\"{html.escape(url_ia)}\">📊 Resumen IA</a> | <a href=\"{html.escape(url_trade)}\">🔶 Tradear</a>\n\n"
        )

    enviar_texto_telegram(cuerpo)


def publicar_excel_diario(stats, fecha_cierre_str):
    caption = (
        f"📊 <b>Planilla Unificada Actualizada ({fecha_cierre_str}):</b> "
        f"{EXCEL_UNIFICADA_NOV_DIC_FILE} • Comparativa + Asistente IA + Cruce Pre-Explosión ({stats['total_aciertos']} aciertos)."
    )
    return enviar_telegram_documento(EXCEL_AUDITORIA_FILE, caption)


def publicar_reporte_semanal_y_auditoria(reinas, segunda_ola, dias_count, aciertos, stats, reporte_ia=None, enviar_excel=True):
    fecha_str = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    if reinas:
        fname = generar_grafico_semanal(reinas, dias_count)
        dictamen = generar_dictamen_ia("SEMANAL", reinas, reporte_ia)

        caption = (
            f"👑 <b>CONSOLIDADO SEMANAL GANADORAS</b>\n"
            f"📅 <code>{fecha_str}</code> | Ventana: <b>{dias_count} días</b>"
        )
        if fname:
            enviar_telegram_foto(fname, caption)
            time.sleep(0.5)

        cuerpo = f"💡 <i>{html.escape(dictamen)}</i>\n\n"
        cuerpo += "📊 <b>RANKING DE RECURRENCIA SEMANAL:</b>\n"
        for idx, item in enumerate(reinas[:8], start=1):
            sim = item["ticker"]
            precio_str = formatear_precio(item["precio_actual"])
            cuerpo += (
                f"{idx}. <b>{sim}</b> — <b>{item['veces']}x</b> en Top | Máx: <b>+{item['gain_max']:.1f}%</b> | Actual: <code>{precio_str}</code> ({item['retroceso_pct']:+.1f}% vs pico)\n"
            )

        cuerpo += "\n🎯 <b>OPORTUNIDADES SEGUNDA OLA (Ganadora Semanal Spot en Retroceso):</b>\n"
        if segunda_ola:
            for item in segunda_ola:
                sim = item["ticker"]
                precio_str = formatear_precio(item["precio_actual"])
                url_trade = f"https://www.binance.com/es/trade/{sim}_USDT"
                cuerpo += (
                    f"• <b>{sim}</b> ({item['veces']}d en Top) | Retroceso: <b>{item['retroceso_pct']:.1f}%</b> | Rango hoy: {item['pos_rango_hoy']:.0f}% | <code>{precio_str}</code> "
                    f"(<a href=\"{html.escape(url_trade)}\">🔶 Tradear</a>)\n"
                )
        else:
            cuerpo += "<i>Sin ganadoras semanales en zona óptima de retroceso (-6% a -22% en piso) hoy.</i>\n"

        enviar_texto_telegram(cuerpo)
        time.sleep(0.5)

    demora_txt = (
        f"{stats['demora_prom_dias']}d prom | Mediana: {stats['demora_mediana_dias']}d | P75: {stats.get('demora_p75_dias')}d"
        if stats["demora_prom_dias"] is not None
        else "En acumulación de datos"
    )
    tramos = stats.get("tramos_demora") or {}
    msg_auditoria = (
        f"📐 <b>AUDITORÍA REALIDAD (RADAR E1/E2 ➔ GANADORA)</b>\n"
        f"📅 <code>{fecha_str}</code>\n\n"
        f"• Monedas rastreadas desde Radar: <b>{stats['total_registradas']}</b>\n"
        f"• Convertidas en Ganadoras (Aciertos): <b>{stats['total_aciertos']}</b>\n"
        f"• En ventana de espera activa: <b>{stats['total_pendientes']}</b>\n"
        f"• ⏱️ <b>Demora en aciertos Radar ➔ Ganadora:</b> <code>{demora_txt}</code>\n"
        f"• 📊 <b>Tramos demora:</b> <code>0-10d: {tramos.get('0-10d', 0)} | 11-25d: {tramos.get('11-25d', 0)} | 26-45d: {tramos.get('26-45d', 0)} | >45d: {tramos.get('>45d', 0)}</code>\n"
        f"• 📈 <b>Subida promedio al ganar:</b> <code>+{stats['subida_prom_pct']}%</code>\n\n"
    )
    if aciertos:
        msg_auditoria += "✅ <b>Últimos aciertos confirmados (Radar ➔ Top Ganadoras):</b>\n"
        for a in sorted(aciertos, key=lambda x: x.get("fecha_ganadora", ""), reverse=True)[:6]:
            tag = "🏆" if a.get("es_oro") else "🟢"
            msg_auditoria += (
                f"{tag} <b>{a['ticker']}</b>: Radar <code>{a['fecha_verde'][5:]}</code> ➔ Ganó <code>{a['fecha_ganadora'][5:]}</code> "
                f"(<b>{a['dias_demora']}d</b> | <b>+{a['subida_24h_dia_pct']:.1f}%</b>)\n"
            )
    enviar_texto_telegram(msg_auditoria)
    if enviar_excel:
        time.sleep(0.5)
        enviar_telegram_documento(
            EXCEL_AUDITORIA_FILE,
            f"📊 <b>Planilla Unificada Actualizada:</b> {EXCEL_UNIFICADA_NOV_DIC_FILE} • Comparativa + Asistente IA + Cruce Pre-Explosión ({stats['total_aciertos']} aciertos)."
        )


if __name__ == "__main__":
    print(f"🏆 EJECUTANDO BOT MONEDAS GANADORAS V6.10 UNIFICADA - {ahora_art().strftime('%Y-%m-%d %H:%M:%S')} ART")
    session = crear_sesion_binance()
    simbolos_activos = obtener_simbolos_spot_activos(session)
    orden_binance = obtener_orden_ranking_binance(session)
    datos = obtener_datos_binance(session)

    if datos and simbolos_activos:
        historial = cargar_historial_ganadoras()
        hidratar_historial_desde_archivos_previos(historial)
        completar_historial_mes_binance(session, simbolos_activos, historial)
        ref_pre_exp = cargar_referencia_pre_explosion(historial)

        top_10_dia, mapa_actual = ejecutar_etapa_1_diaria(datos, simbolos_activos, historial, orden_binance)
        total_dias = len(historial.get("dias", {}))

        reinas, segunda_ola, dias_count = ejecutar_etapa_2_semanal(historial, mapa_actual)

        aciertos, pendientes, stats, reporte_ia = ejecutar_etapa_3_auditoria_verde(
            historial, mapa_actual, reinas, segunda_ola, ref_pre_exp
        )
        sincronizar_con_radar_pre_explosion(segunda_ola, historial, mapa_actual)

        datos_live = obtener_datos_binance(session)
        if datos_live:
            top_20_live, mapa_live = procesar_tickers_espejo_binance(datos_live, simbolos_activos, orden_binance)
            if top_20_live:
                top_10_dia = top_20_live[:10]
                mapa_actual.update(mapa_live)
                hoy_live_str = ahora_art().strftime("%Y-%m-%d")
                historial["dias"][hoy_live_str] = top_20_live
                historial["ultima_actualizacion"] = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
                guardar_historial_ganadoras(historial)
                reinas, segunda_ola, dias_count = ejecutar_etapa_2_semanal(historial, mapa_actual)
                aciertos, pendientes, stats, reporte_ia = ejecutar_etapa_3_auditoria_verde(
                    historial, mapa_actual, reinas, segunda_ola, ref_pre_exp
                )
                sincronizar_con_radar_pre_explosion(segunda_ola, historial, mapa_actual)

        publicar_reporte_diario(top_10_dia, total_dias, reporte_ia)

        hoy = ahora_art()
        hoy_str = hoy.strftime("%Y-%m-%d")
        forzar_semanal = os.getenv("FORZAR_SEMANAL", "").strip() == "1"
        es_domingo = (hoy.weekday() == 6)

        if (es_domingo or forzar_semanal or total_dias % 7 == 0) and historial.get("ultimo_reporte_semanal") != hoy_str and dias_count >= 1:
            time.sleep(0.5)
            publicar_reporte_semanal_y_auditoria(reinas, segunda_ola, dias_count, aciertos, stats, reporte_ia, enviar_excel=False)
            historial["ultimo_reporte_semanal"] = hoy_str

        time.sleep(0.5)
        if publicar_excel_diario(stats, hoy.strftime("%Y-%m-%d %H:%M ART")):
            historial["ultimo_envio_excel"] = hoy.strftime("%Y-%m-%d %H:%M:%S ART")
        guardar_historial_ganadoras(historial)
    else:
        print("❌ ERROR: Sin datos o sin símbolos activos de Binance.")
