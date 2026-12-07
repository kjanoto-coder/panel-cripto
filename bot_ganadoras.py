#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT MONEDAS GANADORAS V6.10 UNIFICADA (ARCHIVO UNIFICADO PERSISTENTE + NOV/DIC + COMPARATIVA)
- Trabaja de forma continua sobre el archivo Excel unificado del repositorio
- Preserva formato, colores y cuadrícula de hojas mensuales y actualiza COMPARATIVA_MENSUAL
- Calcula demora por tramos (0-10d, 11-25d, 26-45d, >45d), promedio, mediana y P75
- Refresca precios y % en vivo antes de enviar el reporte a Telegram y adjuntar el Excel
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

# Archivo unificado principal en el repositorio (ajustar si subiste otro nombre exacto)
EXCEL_UNIFICADO_PRINCIPAL = "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx"
EXCEL_AUDITORIA_FILE = EXCEL_UNIFICADO_PRINCIPAL
EXCEL_UNIFICADA_NOV_DIC_FILE = EXCEL_UNIFICADO_PRINCIPAL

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
    tramos = {"0-10d": 0, "11-25d": 0, "26-45d": 0, ">45d": 0}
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
        try:
            return datetime.strptime(m_iso.group(1).replace("/", "-"), "%Y-%m-%d").date()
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
    for cand in [
        EXCEL_UNIFICADO_PRINCIPAL,
        "AUDITORIA_VERDE_GANADORAS_UNIFICADA_NOV_DIC.xlsx",
    ]:
        found = buscar_archivo_repo(cand)
        if found:
            return found
    matches = sorted(glob.glob("AUDITORIA_VERDE_GANADORAS_UNIFICADA*.xlsx"))
    return matches[-1] if matches else EXCEL_UNIFICADO_PRINCIPAL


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


def _extraer_dias_desde_hoja_cuadricula(ws, anio_def=2026, mes_def=11):
    """Extrae bloques diarios desde hojas en formato cuadrícula (N° | NOMBRE | Base 0% | $ Actual | % subida)."""
    agrupados = {}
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
                # Verificar subcabecera en fila r+1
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
    return agrupados


def hidratar_historial_desde_archivos_previos(historial):
    dias_dict = historial.setdefault("dias", {})
    agregados = 0
    ruta_unif = resolver_archivo_unificado()
    candidatos = [ruta_unif] + sorted(glob.glob("AUDITORIA_VERDE_GANADORAS*.xlsx"))

    for ruta in candidatos:
        if not ruta or not os.path.exists(ruta):
            continue
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True)
            for sname in wb.sheetnames:
                u = sname.upper()
                if "NOVIEMBRE" in u or "DICIEMBRE" in u:
                    m_yr = re.search(r"20\d{2}", u)
                    yr = int(m_yr.group(0)) if m_yr else 2026
                    mes_def = 11 if "NOVIEMBRE" in u else 12
                    extraidos = _extraer_dias_desde_hoja_cuadricula(wb[sname], anio_def=yr, mes_def=mes_def)
                    for f_str, lista in extraidos.items():
                        if lista and len(dias_dict.get(f_str, [])) == 0:
                            dias_dict[f_str] = lista
                            agregados += 1
        except Exception as e:
            print(f"⚠️ Error leyendo historial previo desde {ruta}: {e}")

    if agregados > 0:
        guardar_historial_ganadoras(historial)
        print(f"✅ Historial hidratado con {agregados} días desde el archivo unificado.")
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
    params = {"symbol": sym, "interval": "1d", "startTime": start_ms, "endTime": end_ms, "limit": 40}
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

    inicio_busqueda = primer_dia_mes - timedelta(days=1)
    start_ms = int(datetime(inicio_busqueda.year, inicio_busqueda.month, inicio_busqueda.day, 0, 0, tzinfo=TZ_ART).timestamp() * 1000)
    end_ms = int(datetime(ayer_dt.year, ayer_dt.month, ayer_dt.day, 23, 59, 59, tzinfo=TZ_ART).timestamp() * 1000)

    simbolos_filtrados = [s for s in sorted(simbolos_activos) if s.endswith("USDT") and es_simbolo_valido(s[:-4])]
    candidatas_por_fecha = {f: [] for f in fechas_faltantes}
    faltantes_set = set(fechas_faltantes)

    with ThreadPoolExecutor(max_workers=12) as executor:
        futuros = {executor.submit(_fetch_klines_1d_simbolo, session, sym, start_ms, end_ms): sym for sym in simbolos_filtrados}
        for fut in as_completed(futuros):
            sym, klines = fut.result()
            base = sym[:-4]
            for k in klines:
                try:
                    f_str = datetime.fromtimestamp(int(k[6]) / 1000.0, tz=TZ_ART).strftime("%Y-%m-%d")
                    if f_str not in faltantes_set:
                        continue
                    open_p, high_p, low_p, close_p, quote_vol = float(k[1]), float(k[2]), float(k[3]), float(k[4]), float(k[7])
                    if open_p <= 0 or close_p <= 0:
                        continue
                    cambio_pct = ((close_p - open_p) / open_p) * 100.0
                    if quote_vol >= 50_000 and cambio_pct > 0.0:
                        pos_rango = round(((close_p - low_p) / (high_p - low_p)) * 100, 1) if high_p > low_p else 50.0
                        candidatas_por_fecha[f_str].append({
                            "symbol": sym, "ticker": base, "precio_base": round(open_p, 8),
                            "precio": round(close_p, 8), "cambio_24h": round(cambio_pct, 2),
                            "vol_usdt": round(quote_vol, 2), "high": high_p, "low": low_p, "pos_rango": pos_rango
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
        "primera_fecha": f_norm, "fecha_real_confirmada": bool(fecha_es_real),
        "ultima_fecha": f_norm, "sem_ini": sem_ini, "precio_radar": p_val,
        "precio_radar_reciente": p_val, "veces_radar": 0,
        "secuencia": secuencia or sem_ini, "estructura": estructura or "Radar E1/E2",
        "prob_rebote": prob_rebote, "cerrada_ganadora": False,
        "fecha_cierre": "", "precio_cierre": 0.0, "subida_cierre_pct": 0.0
    })
    entry["veces_radar"] += 1

    debe_actualizar_primera = (
        (fecha_es_real and not entry.get("fecha_real_confirmada"))
        or (fecha_es_real == entry.get("fecha_real_confirmada") and f_norm < entry["primera_fecha"])
        or (not fecha_es_real and not entry.get("fecha_real_confirmada") and f_norm < entry["primera_fecha"])
    )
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
        if ("->" in sec_s or "➔" in sec_s or "→" in sec_s) and len(sec_s) >= len(actual_sec):
            entry["secuencia"] = sec_s
        elif actual_sec in ("", "-", "🟢 VERDE", "🟢 CAZADOR_E1"):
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
    perlas = cargar_json_dict(HISTORIAL_PERLAS_FILE)
    pre_rep = cargar_json_dict(REPORTE_PRE_EXPLOSION_FILE)
    fecha_base_perlas_dt = parsear_fecha_segura(perlas.get("fecha", ""))
    fecha_base_perlas = fecha_base_perlas_dt.strftime("%Y-%m-%d") if fecha_base_perlas_dt else hoy_str

    if isinstance(pre_rep, dict):
        for bloque_key in ("autopsia_ganadoras", "trazabilidad_patrones", "historial_detecciones"):
            bloque = pre_rep.get(bloque_key)
            items_b = list(bloque.values()) if isinstance(bloque, dict) else (bloque if isinstance(bloque, list) else [])
            for it in items_b:
                if not isinstance(it, dict):
                    continue
                base = limpiar_ticker(it.get("symbol") or it.get("ticker") or it.get("moneda") or it.get("base"))
                if not es_simbolo_valido(base):
                    continue
                f_dt = parsear_fecha_segura(it.get("primera_deteccion") or it.get("fecha_deteccion") or it.get("fecha_radar") or it.get("fecha") or "")
                f_str = f_dt.strftime("%Y-%m-%d") if f_dt else hoy_str
                p_val = float(it.get("precio_deteccion") or it.get("precio_inicial") or it.get("precio_actual") or 0.0)
                ruta_txt = str(it.get("ruta_colores") or it.get("secuencia_colores") or it.get("secuencia") or "🟢 -> 🔴").strip()
                sem_ini = str(it.get("semaforo_inicial") or it.get("etapa_inicial") or "🟢").strip()
                es_cerrada = ("GANADORA" in str(it.get("estado") or "").upper()) or bool(it.get("fecha_ganadora"))
                _registrar_en_ref(
                    ref, base, f_str, p_val, sem_ini, secuencia=ruta_txt,
                    cerrada_ganadora=es_cerrada, fecha_cierre=hoy_str if es_cerrada else "", fecha_es_real=bool(f_dt)
                )

    for fuente_dict, sem_def in [
        (perlas.get("graduadas_pre_explosion") or {}, "🟢 VERDE"),
        (perlas.get("activas") or {}, "🟢 CAZADOR_E1"),
        (perlas.get("posta") or {}, "🏆 TOP_E1"),
        (perlas.get("cerradas_ganadoras") or {}, "✅ CERRADA_GANADORA_V82"),
    ]:
        if isinstance(fuente_dict, dict):
            for k, val in fuente_dict.items():
                if not isinstance(val, dict):
                    continue
                base = limpiar_ticker(val.get("symbol") or val.get("base") or k)
                if not es_simbolo_valido(base):
                    continue
                f_dt = parsear_fecha_segura(val.get("primera_deteccion") or val.get("fecha_iso") or val.get("fecha") or "")
                f_str = f_dt.strftime("%Y-%m-%d") if f_dt else fecha_base_perlas
                p_val = float(val.get("precio_ref") or val.get("precio_entrada") or val.get("precio") or 0.0)
                es_cerrada = ("GANADORA" in str(val.get("estado") or "").upper()) or (sem_def == "✅ CERRADA_GANADORA_V82")
                _registrar_en_ref(
                    ref, base, f_str, p_val, val.get("etapa") or sem_def,
                    cerrada_ganadora=es_cerrada, fecha_cierre=hoy_str if es_cerrada else "", fecha_es_real=bool(f_dt)
                )

    return ref


def absorber_verdes_desde_pre_explosion(historial, mapa_actual, ref_pre_exp=None):
    reg = historial.setdefault("registro_verdes", {})
    hoy_dt = ahora_art().date()
    hoy_str = hoy_dt.strftime("%Y-%m-%d")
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
            if sym not in reg:
                reg[sym] = {
                    "symbol": sym, "ticker": mon, "fecha_verde": f_p, "ts_verde": f"{f_p} 00:00",
                    "precio_verde": p_p, "sem_ini": info_p.get("sem_ini", "🟢 VERDE"),
                    "es_oro": False, "estado": "PENDIENTE", "fecha_ganadora": "",
                    "precio_ganadora": 0.0, "subida_real_pct": 0.0, "subida_24h_dia_pct": 0.0, "dias_demora": None
                }
            if info_p.get("cerrada_ganadora") and reg[sym].get("estado") != "ACIERTO":
                reg[sym]["estado"] = "ACIERTO"
                reg[sym]["fecha_ganadora"] = hoy_str
                reg[sym]["precio_ganadora"] = float(mapa_actual.get(sym, {}).get("precio") or p_p)
                reg[sym]["dias_demora"] = max(0, (hoy_dt - f_dt).days)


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
                "moneda": mon, "symbol": f"{mon}USDT", "es_spot_puro": es_spot_puro_operativo(mon),
                "veces": 0, "primera_fecha": f_str, "ultima_fecha": f_str, "base": p_base,
                "min": min([x for x in (p_base, p_act, p_lo) if x > 0], default=p_base),
                "max": max([x for x in (p_base, p_act, p_hi) if x > 0], default=p_act),
            })
            rec["veces"] += 1
            rec["ultima_fecha"] = f_str
            for cand_p in (p_base, p_act, p_lo):
                if cand_p > 0 and (rec["min"] <= 0 or cand_p < rec["min"]):
                    rec["min"] = cand_p
            for cand_p in (p_base, p_act, p_hi):
                if cand_p > rec["max"]:
                    rec["max"] = cand_p

    filas = []
    for mon, r in por_moneda.items():
        actual_live = mapa_actual.get(r["symbol"], {})
        p_actual = float(actual_live.get("precio") or r["max"])
        if p_actual > r["max"]:
            r["max"] = p_actual
        if p_actual > 0 and (r["min"] <= 0 or p_actual < r["min"]):
            r["min"] = p_actual
        rango = r["max"] - r["min"]
        pos_rango = max(0.0, min(1.0, ((p_actual - r["min"]) / rango) if rango > 0 else 0.5))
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
            f_rad = pre.get("primera_fecha", "-")
            try:
                d_ant = (datetime.strptime(r["primera_fecha"], "%Y-%m-%d").date() - datetime.strptime(f_rad, "%Y-%m-%d").date()).days
                ant_txt = f"{d_ant}d antes" if d_ant > 0 else ("0d (Mismo día)" if d_ant == 0 else f"Post-win ({abs(d_ant)}d)")
            except Exception:
                ant_txt = "-"
            en_radar_txt = "✅ SÍ"
            sec_txt = str(pre.get("secuencia") or "🟢 -> 🔴")
            prob_txt = f"{pre.get('prob_rebote', 0.0)*100:.0f}%" if pre.get("prob_rebote") else "-"
        else:
            f_rad, ant_txt, en_radar_txt, sec_txt, prob_txt = "-", "-", "➖ NO", "Fuera de radar previo", "-"

        filas.append({
            "moneda": mon, "es_spot_puro": r["es_spot_puro"], "veces": r["veces"],
            "primera_fecha": r["primera_fecha"], "ultima_fecha": r["ultima_fecha"],
            "base": r["base"], "min": r["min"], "max": r["max"], "actual": p_actual,
            "pos_rango": round(pos_rango, 3), "estado_lat": estado_lat, "en_radar": en_radar_txt,
            "fecha_radar": f_rad, "anticipacion": ant_txt, "secuencia": sec_txt, "prob_rebote": prob_txt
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
            if not es_spot_puro_operativo(base) or float(item.get("cambio_hoy", 0.0)) >= UMBRAL_GANADORA_PCT:
                continue
            sugeridas[f"{base}USDT"] = {
                "symbol": f"{base}USDT", "base": base, "precio_ref": item["precio_actual"],
                "retroceso_pico_pct": item["retroceso_pct"], "veces_semana": item["veces"],
                "fecha_iso": hoy_str, "fecha_corta": corta_str, "origen": "SEGUNDA_OLA_GANADORAS_V610"
            }
        perlas["sugerencias_segunda_ola"] = sugeridas
        with open(ruta_perlas, "w", encoding="utf-8") as f:
            json.dump(perlas, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ No se pudo sincronizar con {HISTORIAL_PERLAS_FILE}: {e}")


def obtener_simbolos_spot_activos(session):
    for url in ["https://api.binance.com/api/v3/exchangeInfo", "https://data-api.binance.vision/api/v3/exchangeInfo"]:
        try:
            res = session.get(url, timeout=12)
            if res.status_code == 200:
                activos = {
                    s.get("symbol") for s in res.json().get("symbols", [])
                    if s.get("status") == "TRADING" and s.get("isSpotTradingAllowed", True)
                    and s.get("quoteAsset") == "USDT" and es_simbolo_valido(s.get("baseAsset", ""))
                }
                if activos:
                    return activos
        except Exception as e:
            print(f"⚠️ Error exchangeInfo {url}: {e}")
    return set()


def obtener_orden_ranking_binance(session):
    orden_map = {}
    for url in [
        "https://www.binance.com/bapi/composite/v1/public/marketing/symbol/list",
        "https://www.binance.com/bapi/asset/v2/public/asset-service/product/get-products?includeEtf=false"
    ]:
        try:
            r = session.get(url, timeout=8)
            if r.status_code == 200:
                items = r.json().get("data") if isinstance(r.json(), dict) else []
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
    for url in ["https://api.binance.com/api/v3/ticker/24hr", "https://data-api.binance.vision/api/v3/ticker/24hr"]:
        try:
            res = session.get(url, timeout=15)
            if res.status_code == 200 and isinstance(res.json(), list) and len(res.json()) > 0:
                return res.json()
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
            if precio <= 0 or int(t.get("count", 0) or 0) <= 0:
                continue
            info_ticker = {
                "symbol": sym, "ticker": base, "es_spot_puro": es_spot_puro_operativo(base),
                "precio_base": calcular_precio_base_0(precio, cambio_24h, open_price),
                "precio": precio, "cambio_24h": round(cambio_24h, 2),
                "vol_usdt": round(vol_usdt, 2), "high": high, "low": low,
                "pos_rango": round(((precio - low) / (high - low)) * 100, 1) if high > low else 50.0,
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
    fechas_7d = [f for f in sorted(dias_dict.keys()) if parsear_fecha_segura(f) and 0 <= (hoy_dt - parsear_fecha_segura(f)).days <= 7]

    acumulado = {}
    for f_str in fechas_7d:
        for item in dias_dict.get(f_str, []):
            base = limpiar_ticker(item.get("ticker") or item.get("symbol"))
            if not es_simbolo_valido(base):
                continue
            sym = f"{base}USDT"
            rec = acumulado.setdefault(sym, {
                "symbol": sym, "ticker": base, "es_spot_puro": es_spot_puro_operativo(base),
                "veces": 0, "dias": [], "gains": [],
                "precio_pico": item.get("high") or item["precio"], "ultimo_precio_win": item["precio"]
            })
            rec["veces"] += 1
            if f_str not in rec["dias"]:
                rec["dias"].append(f_str)
            rec["gains"].append(item["cambio_24h"])
            rec["precio_pico"] = max(rec["precio_pico"], item.get("high") or item["precio"])
            rec["ultimo_precio_win"] = item["precio"]

    reinas_semanales, segunda_ola = [], []
    for sym, info in acumulado.items():
        actual = mapa_actual.get(sym)
        precio_actual = actual["precio"] if actual else info["ultimo_precio_win"]
        cambio_hoy = actual["cambio_24h"] if actual else 0.0
        pos_rango_hoy = actual["pos_rango"] if actual else 50.0
        vol_hoy = actual["vol_usdt"] if actual else 0.0
        retroceso = round(((precio_actual - info["precio_pico"]) / info["precio_pico"]) * 100, 2) if info["precio_pico"] > 0 else 0.0
        resumen = {
            "symbol": sym, "ticker": info["ticker"], "es_spot_puro": info["es_spot_puro"],
            "veces": info["veces"], "dias_str": ", ".join([d[5:] for d in info["dias"]]),
            "gain_max": round(max(info["gains"]), 2),
            "gain_prom": round(sum(info["gains"]) / len(info["gains"]), 2),
            "precio_pico": info["precio_pico"], "precio_actual": precio_actual,
            "cambio_hoy": cambio_hoy, "pos_rango_hoy": pos_rango_hoy,
            "retroceso_pct": retroceso, "vol_hoy": vol_hoy
        }
        reinas_semanales.append(resumen)
        if actual and info["es_spot_puro"] and vol_hoy >= 250_000 and (-22.0 <= retroceso <= -6.0) and (pos_rango_hoy <= 38.0) and (-3.0 <= cambio_hoy <= 4.0):
            segunda_ola.append(resumen)

    reinas_semanales.sort(key=lambda x: (x["veces"], x["gain_max"]), reverse=True)
    segunda_ola.sort(key=lambda x: (x["veces"], -x["pos_rango_hoy"]), reverse=True)
    return reinas_semanales[:10], segunda_ola[:5], len(fechas_7d)


def construir_top10_referencia_ganadoras(top_ia):
    out = []
    for idx, item in enumerate(top_ia[:10], start=1):
        etiqueta = "✅ PRIORIDAD" if (idx <= 5 and item["segunda_ola"]) else ("🟢 VERDE" if (idx <= 5 and (item["veces_mes"] >= 2 or item["veces_semana"] >= 2)) else "👁️ SEGUIMIENTO")
        out.append({
            "rank": idx, "symbol": item["symbol"], "ticker": item["ticker"], "etiqueta": etiqueta,
            "veces_mes": item["veces_mes"], "veces_semana": item["veces_semana"],
            "cambio_hoy_pct": item["cambio_hoy_pct"], "retroceso_pico_pct": item["retroceso_pico_pct"],
            "estado_tactico": item["estado_tactico"], "nota": item["nota_ia"]
        })
    return out


def ejecutar_asistente_ia_ganadoras(historial, mapa_actual, reinas_semanales, segunda_ola, stats_verde, tabla_cruce=None):
    ahora_dt = ahora_art()
    anio_mes = (ahora_dt.year, ahora_dt.month)
    dias_dict = historial.get("dias", {})
    reg_verdes = historial.get("registro_verdes", {})

    acum_mes, dias_mes_count = {}, 0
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
            rec = acum_mes.setdefault(sym, {
                "symbol": sym, "ticker": base, "es_spot_puro": es_spot_puro_operativo(base),
                "veces_mes": 0, "dias_mes": [], "gains": [], "precio_pico_mes": item.get("high") or item.get("precio", 0.0)
            })
            rec["veces_mes"] += 1
            rec["dias_mes"].append(f_str[5:])
            rec["gains"].append(float(item.get("cambio_24h", 0.0)))
            rec["precio_pico_mes"] = max(rec["precio_pico_mes"], float(item.get("high") or item.get("precio", 0.0)))

    sem_map = {x["symbol"]: x for x in reinas_semanales}
    ola_set = {x["symbol"] for x in segunda_ola}
    candidatas_ia = []

    for sym, info in acum_mes.items():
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
        es_reinc = (info["veces_mes"] >= 2) or (veces_sem >= 3)

        score_base = info["veces_mes"] * 6 + veces_sem * 5 + (12 if es_segunda_ola else 0) + (5 if tiene_verde else 0)
        if retroceso < -35.0:
            score_base -= 10
        elif retroceso < -22.0:
            score_base -= 5
        if cambio_hoy >= UMBRAL_GANADORA_PCT or pos_rango >= 88.0:
            score_base -= 6
        if not info["es_spot_puro"]:
            score_base -= 8
        bonus = max(0, min(35, score_base))

        if not info["es_spot_puro"]:
            estado_tactico, accion = "FILTRO_NO_SPOT_PURO", "EXCLUIR_OPERATIVA_SPOT"
        elif es_segunda_ola:
            estado_tactico, accion = "SEGUNDA_OLA_SOPORTE", "PRIORIDAD_COMPRA_RETROCESO"
        elif cambio_hoy >= UMBRAL_GANADORA_PCT or pos_rango >= 88.0:
            estado_tactico, accion = "IMPULSO_EXTENDIDO", "NO_PERSEGUIR_ESPERAR_RETEST"
        elif retroceso < -22.0 and es_reinc:
            estado_tactico, accion = "REINCIDENTE_RETROCESO_PROFUNDO", "VIGILAR_PISO_NO_APURAR"
        elif es_reinc:
            estado_tactico, accion = "LIDER_REINCIDENTE_ACTIVO", "SEGUIMIENTO_CON_BONUS"
        else:
            estado_tactico, accion = "GANADORA_PUNTUAL", "OBSERVAR_CONTINUIDAD"

        candidatas_ia.append({
            "symbol": sym, "ticker": info["ticker"], "es_spot_puro": info["es_spot_puro"],
            "veces_mes": info["veces_mes"], "veces_semana": veces_sem,
            "gain_max_mes": round(max(info["gains"]), 2),
            "gain_max_mes_dec": round(max(info["gains"]) / 100.0, 4),
            "precio_actual": p_act, "cambio_hoy_pct": cambio_hoy,
            "cambio_hoy_dec": round(cambio_hoy / 100.0, 4),
            "retroceso_pico_pct": retroceso, "retroceso_pico_dec": round(retroceso / 100.0, 4),
            "segunda_ola": es_segunda_ola, "es_reincidente_efectiva": es_reinc,
            "bonus_matriz": bonus, "estado_tactico": estado_tactico, "accion_sugerida": accion,
            "nota_ia": f"Reincidente ({info['veces_mes']}x mes / {veces_sem}x sem, máx +{round(max(info['gains']), 2)}%)."
        })

    candidatas_ia.sort(key=lambda x: (-x["bonus_matriz"], -x["veces_mes"], -x["gain_max_mes"]))
    top_ia = candidatas_ia[:25]
    diagnostico_global = (
        f"Mes con {dias_mes_count} días auditados. Conversión Radar->Ganadora: "
        f"{stats_verde.get('total_aciertos', 0)} aciertos (demora prom {stats_verde.get('demora_prom_dias', 'N/D')}d / "
        f"mediana {stats_verde.get('demora_mediana_dias', 'N/D')}d / P75 {stats_verde.get('demora_p75_dias', 'N/D')}d)."
    )

    reporte_json = {
        "etapa": "MONEDAS_GANADORAS", "version": "V6.10",
        "actualizado_art": ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART"),
        "dias_mes_auditados": dias_mes_count, "diagnostico_global": diagnostico_global,
        "parametros_verde_ganadora": stats_verde,
        "lideres_reincidentes_mes": [c for c in top_ia if c["es_reincidente_efectiva"] and c["es_spot_puro"] and c["estado_tactico"] != "REINCIDENTE_RETROCESO_PROFUNDO"],
        "oportunidades_segunda_ola": [c for c in top_ia if c["segunda_ola"]],
        "top10_referencia_traders": construir_top10_referencia_ganadoras(top_ia),
        "ranking_asistente_ia": top_ia,
        "cruce_patrones_resumen": (tabla_cruce or [])[:40]
    }
    try:
        with open(REPORTE_IA_GANADORAS_FILE, "w", encoding="utf-8") as f:
            json.dump(reporte_json, f, ensure_ascii=False, indent=2)
    except Exception:
        pass
    return reporte_json


def ejecutar_etapa_3_auditoria_verde(historial, mapa_actual, reinas_semanales, segunda_ola, ref_pre_exp=None):
    if ref_pre_exp is None:
        ref_pre_exp = cargar_referencia_pre_explosion(historial)
    absorber_verdes_desde_pre_explosion(historial, mapa_actual, ref_pre_exp)
    reg = historial.get("registro_verdes", {})
    dias_dict = historial.get("dias", {})
    hoy_dt = ahora_art().date()
    hoy_str = hoy_dt.strftime("%Y-%m-%d")

    fechas_ordenadas = sorted(dias_dict.keys())
    aciertos, pendientes = [], []

    for sym, info in reg.items():
        f_verde_str = info["fecha_verde"]
        f_verde_dt = parsear_fecha_segura(f_verde_str)
        if info.get("estado") != "ACIERTO":
            for f_win_str in fechas_ordenadas:
                if f_win_str < f_verde_str:
                    continue
                match = next((g for g in dias_dict.get(f_win_str, []) if g["symbol"] == sym), None)
                if match:
                    f_win_dt = parsear_fecha_segura(f_win_str)
                    p_verde = float(info.get("precio_verde") or 0.0)
                    p_win = float(match.get("precio") or 0.0)
                    info.update({
                        "estado": "ACIERTO", "fecha_ganadora": f_win_str, "precio_ganadora": p_win,
                        "subida_real_pct": round(((p_win - p_verde) / p_verde) * 100, 2) if p_verde > 0 else float(match.get("cambio_24h", 0.0)),
                        "subida_24h_dia_pct": float(match.get("cambio_24h", 0.0)),
                        "dias_demora": (f_win_dt - f_verde_dt).days
                    })
                    break
            if info.get("estado") != "ACIERTO":
                live_it = mapa_actual.get(sym, {})
                cambio_live = float(live_it.get("cambio_24h", 0.0))
                p_live = float(live_it.get("precio", 0.0))
                if cambio_live >= UMBRAL_GANADORA_PCT and p_live > 0:
                    p_verde = float(info.get("precio_verde") or 0.0)
                    info.update({
                        "estado": "ACIERTO", "fecha_ganadora": hoy_str, "precio_ganadora": p_live,
                        "subida_real_pct": round(((p_live - p_verde) / p_verde) * 100, 2) if p_verde > 0 else cambio_live,
                        "subida_24h_dia_pct": cambio_live,
                        "dias_demora": max(0, (hoy_dt - f_verde_dt).days)
                    })

        if info.get("estado") == "ACIERTO":
            aciertos.append(info)
        else:
            dias_espera = max(0, (hoy_dt - f_verde_dt).days)
            info["dias_esperando"] = dias_espera
            info["estado"] = "EXPIRADA (>10d)" if dias_espera > 10 else "PENDIENTE"
            pendientes.append(info)

    guardar_historial_ganadoras(historial)

    expiradas_count = len([p for p in pendientes if p.get("estado") == "EXPIRADA (>10d)"])
    pendientes_activas_count = len([p for p in pendientes if p.get("estado") == "PENDIENTE"])
    total_auditadas = len(aciertos) + pendientes_activas_count + expiradas_count
    total_evaluadas = len(aciertos) + expiradas_count
    demoras = [a["dias_demora"] for a in aciertos if a.get("dias_demora") is not None]
    subidas = [a["subida_24h_dia_pct"] for a in aciertos if a.get("subida_24h_dia_pct")]

    stats = {
        "total_registradas": total_auditadas,
        "total_aciertos": len(aciertos),
        "total_pendientes": pendientes_activas_count,
        "total_expiradas": expiradas_count,
        "tasa_acierto_pct": round((len(aciertos) / total_evaluadas) * 100, 1) if total_evaluadas > 0 else 0.0,
        "conversion_global_pct": round((len(aciertos) / max(1, total_auditadas)) * 100, 1),
        "demora_prom_dias": round(sum(demoras) / len(demoras), 1) if demoras else None,
        "demora_mediana_dias": _percentil_lineal(demoras, 50),
        "demora_p75_dias": _percentil_lineal(demoras, 75),
        "tramos_demora": resumir_tramos_demora(demoras),
        "subida_prom_pct": round(sum(subidas) / len(subidas), 1) if subidas else 0.0
    }

    tabla_cruce = construir_tabla_cruce_y_patrones(historial, mapa_actual, ref_pre_exp)
    reporte_ia = ejecutar_asistente_ia_ganadoras(historial, mapa_actual, reinas_semanales, segunda_ola, stats, tabla_cruce)
    generar_excel_auditoria(aciertos, pendientes, stats, mapa_actual, historial, reporte_ia, tabla_cruce)
    return aciertos, pendientes, stats, reporte_ia


def actualizar_hoja_comparativa_mensual(wb, dias_dict):
    sname = "COMPARATIVA_MENSUAL"
    if sname in wb.sheetnames:
        del wb[sname]
    ws = wb.create_sheet(sname)
    ws.views.sheetView[0].showGridLines = True

    header_fill = PatternFill(start_color="0B132B", end_color="0B132B", fill_type="solid")
    sub_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    total_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"), right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"), bottom=Side(style="thin", color="CBD5E1")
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
    todas_monedas, todos_gains = set(), []
    total_dias, total_regs, total_spot, total_nospot = 0, 0, 0, 0

    for f_str in sorted(dias_dict.keys()):
        d = parsear_fecha_segura(f_str)
        if not d:
            continue
        bucket = por_mes.setdefault((d.year, d.month), {"dias": set(), "items": []})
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

        total_dias += len(b["dias"])
        total_regs += len(items)
        total_spot += spot_puro
        total_nospot += no_spot
        todas_monedas |= unicas
        todos_gains.extend(gains)

        vals = [
            f"{MESES_ES[mes]} {anio}", len(b["dias"]), len(items), len(unicas),
            f"{spot_puro} / {no_spot}",
            round(sum(gains) / len(gains), 2) if gains else 0.0,
            _percentil_lineal(gains, 50) or 0.0,
            round(max(gains), 2) if gains else 0.0
        ]
        ws.append(vals)
        for c_i in range(1, len(headers) + 1):
            cell = ws.cell(r_cursor, c_i)
            cell.border = thin_border
            cell.font = Font(name="Arial", size=9.5, bold=(c_i == 1))
        r_cursor += 1

    if total_regs > 0:
        tot_vals = [
            "TOTAL / CONSOLIDADO", total_dias, total_regs, len(todas_monedas),
            f"{total_spot} / {total_nospot}",
            round(sum(todos_gains) / len(todos_gains), 2) if todos_gains else 0.0,
            _percentil_lineal(todos_gains, 50) or 0.0,
            round(max(todos_gains), 2) if todos_gains else 0.0
        ]
        ws.append(tot_vals)
        for c_i in range(1, len(headers) + 1):
            cell = ws.cell(r_cursor, c_i)
            cell.border = thin_border
            cell.fill = total_fill
            cell.font = Font(name="Arial", size=9.5, bold=True, color="0F172A")

    widths = [22, 16, 18, 16, 20, 18, 18, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w


def generar_excel_auditoria(aciertos, pendientes, stats, mapa_actual, historial, reporte_ia, tabla_cruce=None):
    ruta_existente = resolver_archivo_unificado()
    if ruta_existente and os.path.exists(ruta_existente):
        wb = openpyxl.load_workbook(ruta_existente)
    else:
        wb = openpyxl.Workbook()
        wb.remove(wb.active)

    dias_dict = historial.get("dias", {})
    actualizar_hoja_comparativa_mensual(wb, dias_dict)

    # Actualizar hoja de auditoría/resumen si ya existe o crearla manteniendo el resto de pestañas
    if "PARAMETROS_RADAR" in wb.sheetnames:
        ws_res = wb["PARAMETROS_RADAR"]
        ws_res["B2"] = f"Actualizado: {ahora_art().strftime('%Y-%m-%d %H:%M ART')} | Aciertos: {stats['total_aciertos']}"

    wb.save(EXCEL_AUDITORIA_FILE)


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
        ax.text(bar.get_width() + (max_g * 0.02), bar.get_y() + bar.get_height() / 2.0, f"+{g:.1f}%", va="center", ha="left", color="white", fontweight="bold", fontsize=9)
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
        ax.text(bar.get_width() + (max_v * 0.02), bar.get_y() + bar.get_height() / 2.0, f"Máx +{item['gain_max']:.1f}% | {item['veces']}x", va="center", ha="left", color="white", fontweight="bold", fontsize=8.5)
    plt.title(f"CONSOLIDADO SEMANAL GANADORAS ({dias_count} DÍAS)", loc="left", color="#ffd700", fontsize=11, fontweight="bold", pad=14)
    plt.tight_layout()
    plt.savefig(filename, dpi=300, facecolor=fig.get_facecolor(), edgecolor="none")
    plt.close()
    return filename


def generar_dictamen_ia(modo, lista_items, reporte_ia=None):
    if not lista_items:
        return ""
    if isinstance(reporte_ia, dict) and reporte_ia.get("diagnostico_global"):
        return str(reporte_ia["diagnostico_global"]).strip()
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
            requests.post(url, data=payload, files={"photo": photo}, timeout=45)
    except Exception as e:
        print(f"❌ Error enviando foto Telegram: {e}")


def enviar_telegram_documento(doc_path, caption_text):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(doc_path):
        return False
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    payload = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption_text[:1020], "parse_mode": "HTML"}
    if TELEGRAM_TOPIC_ID.isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        with open(doc_path, "rb") as doc:
            res = requests.post(url, data=payload, files={"document": doc}, timeout=45).json()
            return bool(res.get("ok"))
    except Exception as e:
        print(f"❌ Error enviando documento Telegram: {e}")
        return False


def enviar_texto_telegram(texto):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not texto:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {"chat_id": TELEGRAM_CHAT_ID, "text": texto[:3800], "parse_mode": "HTML", "disable_web_page_preview": True}
    if TELEGRAM_TOPIC_ID.isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        requests.post(url, json=payload, timeout=30)
    except Exception as e:
        print(f"⚠️ Error enviando texto Telegram: {e}")


def publicar_reporte_diario(top_10, total_dias_guardados, reporte_ia):
    fecha_str = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    if not top_10:
        return
    fname = generar_grafico_diario(top_10, fecha_str)
    dictamen = generar_dictamen_ia("DIARIO", top_10, reporte_ia)
    if fname:
        enviar_telegram_foto(fname, f"🏆 <b>MONEDAS GANADORAS (24H)</b>\n📅 <code>{fecha_str}</code>")
    cuerpo = f"💡 <i>{html.escape(dictamen)}</i>\n\n"
    for item in top_10:
        sim = item["ticker"]
        uid = int(time.time() * 1000) + random.randint(1, 9999)
        url_ia = f"{BASE_URL_NETLIFY}/?coin={sim}&price={item['precio']}&change={item['cambio_24h']}&high={item['high']}&low={item['low']}&v={sim}_{uid}"
        url_trade = f"https://www.binance.com/es/trade/{sim}_USDT"
        cuerpo += f"#{item['rank']} <b>{sim}</b> (<b>+{item['cambio_24h']:.2f}%</b>) | <code>{formatear_precio(item['precio'])}</code>\n└ <a href=\"{html.escape(url_ia)}\">📊 Resumen IA</a> | <a href=\"{html.escape(url_trade)}\">🔶 Tradear</a>\n\n"
    enviar_texto_telegram(cuerpo)


def publicar_excel_diario(stats, fecha_cierre_str):
    caption = f"📊 <b>Planilla Unificada Actualizada ({fecha_cierre_str}):</b> Nov + Dic + Comparativa ({stats['total_aciertos']} aciertos)."
    return enviar_telegram_documento(EXCEL_AUDITORIA_FILE, caption)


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
        reinas, segunda_ola, _ = ejecutar_etapa_2_semanal(historial, mapa_actual)
        aciertos, pendientes, stats, reporte_ia = ejecutar_etapa_3_auditoria_verde(historial, mapa_actual, reinas, segunda_ola, ref_pre_exp)
        sincronizar_con_radar_pre_explosion(segunda_ola, historial, mapa_actual)

        datos_live = obtener_datos_binance(session)
        if datos_live:
            top_20_live, mapa_live = procesar_tickers_espejo_binance(datos_live, simbolos_activos, orden_binance)
            if top_20_live:
                top_10_dia = top_20_live[:10]
                mapa_actual.update(mapa_live)
                historial["dias"][ahora_art().strftime("%Y-%m-%d")] = top_20_live
                guardar_historial_ganadoras(historial)
                reinas, segunda_ola, _ = ejecutar_etapa_2_semanal(historial, mapa_actual)
                aciertos, pendientes, stats, reporte_ia = ejecutar_etapa_3_auditoria_verde(historial, mapa_actual, reinas, segunda_ola, ref_pre_exp)

        publicar_reporte_diario(top_10_dia, total_dias, reporte_ia)
        hoy = ahora_art()
        if publicar_excel_diario(stats, hoy.strftime("%Y-%m-%d %H:%M ART")):
            historial["ultimo_envio_excel"] = hoy.strftime("%Y-%m-%d %H:%M:%S ART")
        guardar_historial_ganadoras(historial)
    else:
        print("❌ ERROR: Sin datos o sin símbolos activos de Binance.")
