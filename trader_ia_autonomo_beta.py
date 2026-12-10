#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA V5.0 (VIVO CONTINUO + REGISTRO TOTAL + OBSERVACIÓN POST-CIERRE IA)
- Operación en vivo cada 5s sin detenerse; reporte al usuario cada 10m; Excel cada hora; reporte IA 22:00 ART.
- Tolerancia 0 Pérdidas: jamás cierra en negativo; cobra en subida y rota al instante (Asistente+Jefe 2 pasos adelante).
- Registro integral + Post-Cierre IA:
  Cada moneda cerrada queda en observación continua para medir si siguió subiendo o cayó tras la salida,
  evaluando si la salida fue óptima o temprana y proponiendo mejoras reales.
"""

import os
import re
import sys
import json
import glob
import time
import html
import subprocess
from datetime import datetime, timezone, timedelta

for mod, pkg in [
    ("requests", "requests"),
    ("openpyxl", "openpyxl"),
]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TZ_ART = timezone(timedelta(hours=-3))

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or "-1003937091631").strip()
TELEGRAM_TOPIC_ID = (os.getenv("TELEGRAM_TOPIC_ID") or "18574").strip()

# Ciclos separados: ejecución en vivo vs reporte al usuario
MODO_CONTINUO_VIVO = os.getenv("MODO_CONTINUO_VIVO", "true").strip().lower() in ("1", "true", "si", "yes")
SEGUNDOS_POLL_VIVO = int(os.getenv("SEGUNDOS_POLL_VIVO", "5"))
DURACION_SESION_MIN = int(os.getenv("DURACION_SESION_MIN", "55"))
INTERVALO_REPORTE_MIN = int(os.getenv("INTERVALO_REPORTE_MIN", "10"))

ENVIAR_EXCEL_CADA_CORRIDA = os.getenv("ENVIAR_EXCEL_CADA_CORRIDA", "false").strip().lower() in ("1", "true", "si", "yes")
ENVIAR_EXCEL_AHORA = os.getenv("ENVIAR_EXCEL_AHORA", "false").strip().lower() in ("1", "true", "si", "yes")
ENVIAR_REPORTE_DIARIO = os.getenv("ENVIAR_REPORTE_DIARIO", "false").strip().lower() in ("1", "true", "si", "yes")

# Archivos de respaldo e historial
JSON_CEREBRO_CENTRAL = "cerebro_matriz_central.json"
JSON_ESTADO_CENTRAL = "estado_matriz_central.json"
JSON_POOL_VERDE = "historial_pool_verde.json"
EXCEL_MATRIZ_MAESTRA = "MATRIZ_CENTRAL_MAESTRA.xlsx"
EXCEL_HISTORIAL_PREVIO = "AUDITORIA_SEMANAL_PRUEBA.xlsx"

# Archivos de estado y aprendizaje
JSON_ESTADO_BETA = "estado_trader_ia_autonomo_beta.json"
JSON_APRENDIZAJE_BETA = "aprendizaje_trader_ia_beta.json"
JSON_DIARIO_BETA = "reporte_diario_trader_ia_beta.json"
EXCEL_SALIDA_BETA = "TRADER_IA_AUTONOMO_BETA.xlsx"

# Capital y reglas operativas
CAPITAL_BASE_USD = float(os.getenv("CAPITAL_BASE_USD", "3500.0"))
META_SEMANAL_USD = float(os.getenv("META_SEMANAL_USD", "600.0"))
OPERACIONES_SEMANALES_META = int(os.getenv("OPERACIONES_SEMANALES_META", "5"))
DIAS_SPRINT_META = int(os.getenv("DIAS_SPRINT_META", "5"))
MAX_DIAS_MADURACION_VERDE = 7
REINVERTIR_GANANCIA_SEMANAL = os.getenv("REINVERTIR_GANANCIA_SEMANAL", "true").strip().lower() in ("1", "true", "si", "yes")

CERO_PERDIDAS_ESTRICTO = True
PISO_MINIMO_GANANCIA_NETA_PCT = float(os.getenv("PISO_MINIMO_GANANCIA_NETA_PCT", "0.40"))
MAX_DIST_PRE_GATILLO_PCT = float(os.getenv("MAX_DIST_PRE_GATILLO_PCT", "0.80"))
TP1_ROJAS_PCT = float(os.getenv("TP1_ROJAS_PCT", "3.5"))
TP2_ROJAS_PCT = float(os.getenv("TP2_ROJAS_PCT", "7.0"))
TRAILING_ACTIVACION_PCT = float(os.getenv("TRAILING_ACTIVACION_PCT", "1.4"))
TRAILING_RETROCESO_PCT = float(os.getenv("TRAILING_RETROCESO_PCT", "0.5"))
HORAS_OBSERVACION_POST_CIERRE = int(os.getenv("HORAS_OBSERVACION_POST_CIERRE", "24"))

SL_VERDES_PCT = float(os.getenv("SL_VERDES_PCT", "0.0"))
TP1_VERDES_PCT = float(os.getenv("TP1_VERDES_PCT", "8.0"))
TP2_VERDES_PCT = float(os.getenv("TP2_VERDES_PCT", "15.0"))

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX"
}

HTTP_SESSION = requests.Session()
HTTP_SESSION.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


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
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if m:
        try:
            return float(m.group(0))
        except Exception:
            return default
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
    base_sin_ext = os.path.splitext(nombre)[0]
    alt = glob.glob(f"**/{base_sin_ext}*.xlsx", recursive=True)
    if alt:
        alt.sort(key=lambda p: -os.path.getmtime(p))
        return alt[0]
    return ""


def cargar_json(nombre: str) -> dict:
    ruta = buscar_archivo(nombre)
    if not ruta:
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def extraer_dias_ventana(ventana_txt: str) -> float:
    if not ventana_txt:
        return 3.0
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", str(ventana_txt))]
    return max(nums) if nums else 3.0


def obtener_precios_spot() -> dict:
    tickers = []
    for url in [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr",
    ]:
        try:
            r = HTTP_SESSION.get(url, timeout=8)
            if r.status_code == 200 and isinstance(r.json(), list):
                tickers = r.json()
                break
        except Exception:
            continue

    mapa = {}
    for t in tickers:
        sym = str(t.get("symbol") or "")
        if not sym.endswith("USDT"):
            continue
        tk = normalizar_ticker(sym)
        if not tk:
            continue
        try:
            precio = float(t.get("lastPrice", 0))
            if precio <= 0:
                continue
            mapa[tk] = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "precio": precio,
                "cambio_24h": round(float(t.get("priceChangePercent", 0)), 2),
                "vol_usdt": round(float(t.get("quoteVolume", 0)), 2),
            }
        except Exception:
            continue
    return mapa


def cargar_respaldo_excel_maestro() -> tuple[list, set]:
    candidatas_excel = []
    monedas_vetadas_perdida = set()

    ruta_aud = buscar_archivo(EXCEL_HISTORIAL_PREVIO)
    if ruta_aud:
        try:
            wb = openpyxl.load_workbook(ruta_aud, data_only=True)
            if "1_CARTERA_3_TRADERS" in wb.sheetnames:
                ws = wb["1_CARTERA_3_TRADERS"]
                headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
                for r in range(2, ws.max_row + 1):
                    row = {headers[c - 1]: ws.cell(r, c).value for c in range(1, len(headers) + 1) if headers[c - 1]}
                    tk = normalizar_ticker(row.get("Moneda"))
                    if not tk:
                        continue
                    pnl_usd = a_float(row.get("PnL Neto ($)"), 0.0)
                    if pnl_usd < 0:
                        monedas_vetadas_perdida.add(tk)
                    elif pnl_usd > 0:
                        candidatas_excel.append({
                            "ticker": tk,
                            "precio_entrada": a_float(row.get("Precio Actual") or row.get("Precio Entrada"), 0.0),
                            "score": 80.0,
                            "origen": "Respaldo Historial Ganador",
                        })
        except Exception:
            pass

    ruta_mc = buscar_archivo(EXCEL_MATRIZ_MAESTRA)
    if ruta_mc:
        try:
            wb = openpyxl.load_workbook(ruta_mc, data_only=True)
            for sheet in wb.sheetnames:
                ws = wb[sheet]
                headers = [str(ws.cell(3, c).value or ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
                for r in range(4, min(ws.max_row + 1, 40)):
                    row = {headers[c - 1]: ws.cell(r, c).value for c in range(1, len(headers) + 1) if headers[c - 1]}
                    tk = normalizar_ticker(row.get("Moneda") or row.get("Ticker"))
                    if not tk or tk in monedas_vetadas_perdida:
                        continue
                    p_ref = a_float(row.get("Pre-Gatillo ($)") or row.get("Entrada ($)") or row.get("Precio Actual ($)") or row.get("Precio"), 0.0)
                    sc = a_float(row.get("Score") or row.get("Blindaje %") or row.get("Puntaje"), 76.0)
                    candidatas_excel.append({
                        "ticker": tk,
                        "precio_entrada": p_ref,
                        "score": sc,
                        "origen": f"Matriz Maestra ({sheet})",
                    })
        except Exception:
            pass

    return candidatas_excel, monedas_vetadas_perdida


def obtener_ganadoras_mercado(precios_vivo: dict, vetadas: set, top_n: int = 8) -> list:
    candidatas = [
        m for m in precios_vivo.values()
        if m["ticker"] not in vetadas
        and float(m.get("vol_usdt", 0.0)) >= 500_000.0
        and 0.5 <= float(m.get("cambio_24h", 0.0)) <= 18.0
    ]
    candidatas.sort(key=lambda x: (-float(x.get("cambio_24h", 0.0)), -float(x.get("vol_usdt", 0.0))))
    return candidatas[:top_n]


def inicializar_estado_aprendizaje(aprendizaje_previo: dict) -> dict:
    ahora_dt = ahora_art()
    semana_iso = ahora_dt.strftime("%Y-W%V")
    prev = dict(aprendizaje_previo or {})
    misma_semana = (str(prev.get("semana_activa") or semana_iso) == semana_iso)

    posiciones_activas = dict(prev.get("posiciones_activas_sprint") or {}) if misma_semana else {}
    cierres_sprint = list(prev.get("cierres_sprint") or []) if misma_semana else []
    pnl_cerrado = round(float(prev.get("pnl_cerrado_sprint_usd", 0.0)), 2) if misma_semana else 0.0
    cierres_positivos = [c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) >= 0]

    # Observación post-cierre persiste entre semanas para que la IA siga evaluando salidas recientes
    obs_post_cierre = list(prev.get("monedas_en_observacion_post_cierre") or [])

    return {
        "semana_activa": semana_iso,
        "modo_continuo_vivo": MODO_CONTINUO_VIVO,
        "poll_vivo_segundos": SEGUNDOS_POLL_VIVO,
        "intervalo_reporte_min": INTERVALO_REPORTE_MIN,
        "cero_perdidas_estricto": CERO_PERDIDAS_ESTRICTO,
        "trades_cerrados": len(cierres_positivos),
        "ganadoras": len(cierres_positivos),
        "perdedoras": 0,
        "win_rate_pct": 100.0 if cierres_positivos else 0.0,
        "pnl_cerrado_sprint_usd": pnl_cerrado,
        "pnl_sprint_actual_usd": pnl_cerrado,
        "posiciones_activas_sprint": posiciones_activas,
        "cierres_sprint": cierres_positivos,
        "monedas_en_observacion_post_cierre": obs_post_cierre,
        "registro_perdidas_sprint": [],
        "operaciones_aprendizaje": prev.get("operaciones_aprendizaje", {}),
        "observaciones_ciclo": prev.get("observaciones_ciclo", []),
        "stats_por_moneda": prev.get("stats_por_moneda", {}),
        "diagnostico_ia_salidas": prev.get("diagnostico_ia_salidas", {}),
        "sugerencias_mejora": prev.get("sugerencias_mejora", []),
    }


def _actualizar_observacion_post_cierre(obs_list: list, precios_vivo: dict, ahora_dt: datetime) -> list:
    """
    Actualiza en tiempo real todas las monedas cerradas que están en vigilancia post-cierre:
    mide si siguieron subiendo o si fueron a la baja después de nuestra salida.
    """
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    ahora_epoch = ahora_dt.timestamp()
    actualizadas = []

    for item in obs_list[-120:]:
        tk = str(item.get("moneda") or "")
        p_salida = float(item.get("precio_salida", 0.0))
        if not tk or p_salida <= 0:
            continue

        abierta_obs_ts = float(item.get("cierre_epoch") or ahora_epoch)
        horas_transcurridas = round((ahora_epoch - abierta_obs_ts) / 3600.0, 2)
        en_ventana = horas_transcurridas <= HORAS_OBSERVACION_POST_CIERRE

        vivo = precios_vivo.get(tk, {})
        p_act = float(vivo.get("precio") or item.get("precio_actual_post") or p_salida)

        if en_ventana:
            p_max_post = max(float(item.get("precio_maximo_post", p_salida)), p_act)
            p_min_post = min(float(item.get("precio_minimo_post", p_salida)), p_act)
            estado_vig = "EN_OBSERVACION_ACTIVA"
        else:
            p_max_post = float(item.get("precio_maximo_post", p_salida))
            p_min_post = float(item.get("precio_minimo_post", p_salida))
            estado_vig = "OBSERVACION_COMPLETADA_24H"

        var_actual_post_pct = round(((p_act - p_salida) / p_salida) * 100.0, 2)
        max_subida_post_pct = round(((p_max_post - p_salida) / p_salida) * 100.0, 2)
        max_bajada_post_pct = round(((p_min_post - p_salida) / p_salida) * 100.0, 2)

        # Clasificación de comportamiento post-cierre y veredicto IA
        if max_subida_post_pct >= 2.0 and var_actual_post_pct > 0.5:
            tendencia = "SIGUIO_SUBIENDO"
            veredicto_ia = f"SALIDA_TEMPRANA (+{max_subida_post_pct:.2f}% extra tras vender)"
        elif max_bajada_post_pct <= -1.0 and var_actual_post_pct < 0:
            tendencia = "FUE_A_LA_BAJA"
            veredicto_ia = f"SALIDA_OPTIMA (evitó caída de {max_bajada_post_pct:.2f}%)"
        elif var_actual_post_pct > 0.2:
            tendencia = "LEVE_ALZA"
            veredicto_ia = f"SALIDA_BUENA (subió solo {var_actual_post_pct:+.2f}% más)"
        else:
            tendencia = "RETROCESO_O_LATERAL"
            veredicto_ia = f"SALIDA_ACERTADA ({var_actual_post_pct:+.2f}% post-cierre)"

        item.update({
            "estado_observacion": estado_vig,
            "horas_observada": horas_transcurridas,
            "precio_actual_post": p_act,
            "precio_maximo_post": p_max_post,
            "precio_minimo_post": p_min_post,
            "var_actual_post_pct": var_actual_post_pct,
            "max_subida_post_pct": max_subida_post_pct,
            "max_bajada_post_pct": max_bajada_post_pct,
            "tendencia_post_cierre": tendencia,
            "veredicto_ia_salida": veredicto_ia,
            "ultima_revision_art": ts_art,
        })
        actualizadas.append(item)

    return actualizadas


def _plan_salida_cero_perdidas(p_ent: float, p_act: float, p_max: float, tp1_p: float, piso_be_p: float) -> str:
    if p_ent <= 0:
        return "Esperando entrada pre-gatillo filtrada"
    var_pct = ((p_act - p_ent) / p_ent) * 100.0
    max_pct = ((p_max - p_ent) / p_ent) * 100.0
    if var_pct >= TP1_ROJAS_PCT:
        return f"COBRANDO TP1 ({formatear_precio(tp1_p)}) -> pasa a Observación IA"
    if max_pct >= TRAILING_ACTIVACION_PCT:
        trail_p = max(piso_be_p, round(p_max * (1.0 - TRAILING_RETROCESO_PCT / 100.0), 8))
        return f"Trailing 0-Pérdidas en {formatear_precio(trail_p)} (Pico +{max_pct:.2f}%) -> TP1 {formatear_precio(tp1_p)}"
    if p_act >= piso_be_p:
        return f"En subida (+{var_pct:.2f}%): activa Trailing en +{TRAILING_ACTIVACION_PCT:.1f}% | TP1 {formatear_precio(tp1_p)}"
    return f"Custodia 0-Pérdidas (no cierra bajo {formatear_precio(piso_be_p)}) -> Objetivo {formatear_precio(tp1_p)}"


def _puntaje_impulso_alza(var_24h: float, vol_usdt: float, base_score: float = 75.0) -> float:
    bonus_momentum = max(-4.0, min(14.0, var_24h * 0.6))
    bonus_liquidez = 4.0 if vol_usdt >= 2_000_000 else (2.0 if vol_usdt >= 500_000 else 0.0)
    return round(base_score + bonus_momentum + bonus_liquidez, 2)


def ejecutar_ciclo_en_vivo(
    cerebro: dict,
    estado_mc: dict,
    pool_verde_json: dict,
    candidatas_excel: list,
    monedas_vetadas: set,
    precios_vivo: dict,
    aprendizaje: dict,
) -> tuple[dict, list]:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    semana_iso = ahora_dt.strftime("%Y-W%V")

    pnl_cerrado_sprint = round(float(aprendizaje.get("pnl_cerrado_sprint_usd", 0.0)), 2)
    posiciones_activas = dict(aprendizaje.get("posiciones_activas_sprint") or {})
    cierres_sprint = list(aprendizaje.get("cierres_sprint") or [])
    obs_post_cierre = list(aprendizaje.get("monedas_en_observacion_post_cierre") or [])
    eventos_instantaneos = []

    # Actualizar seguimiento en vivo de todas las monedas ya cerradas (en observación post-cierre)
    obs_post_cierre = _actualizar_observacion_post_cierre(obs_post_cierre, precios_vivo, ahora_dt)

    capital_activo = CAPITAL_BASE_USD + max(0.0, pnl_cerrado_sprint) if REINVERTIR_GANANCIA_SEMANAL else CAPITAL_BASE_USD
    slot_usd = round(capital_activo / 3.0, 2)

    e1_top10 = cerebro.get("etapa_1_cazador_top10") or []
    e2_bloque = cerebro.get("etapa_2_preexplosion") or {}
    pool_verde_mc = e2_bloque.get("pool_verde_continuo") or []
    if not pool_verde_mc and isinstance(pool_verde_json.get("monedas"), dict):
        pool_verde_mc = list(pool_verde_json["monedas"].values())
    e3_verdes_mc = cerebro.get("etapa_3_mesa_trader_verdes") or []
    e4_bloque = cerebro.get("etapa_4_mesa_trader_rojas") or {}
    e4_top10_mc = e4_bloque.get("top_10_priorizadas") or []

    stats_m = aprendizaje.get("stats_por_moneda") or {}
    vetadas_total = set(monedas_vetadas)
    for tk_s, st in stats_m.items():
        if int(st.get("ciclos_desvio", 0)) >= 10 and float(st.get("pnl_acum_usd", 0.0)) < -15.0:
            vetadas_total.add(tk_s)

    ganadoras_mercado = obtener_ganadoras_mercado(precios_vivo, vetadas_total, top_n=8)

    # Radar Verdes
    meta_por_tk = {}
    for p in pool_verde_mc:
        tk = normalizar_ticker(p.get("ticker"))
        if tk and tk not in vetadas_total:
            meta_por_tk[tk] = p
    for v in e3_verdes_mc:
        tk = normalizar_ticker(v.get("ticker"))
        if tk and tk not in vetadas_total:
            meta_por_tk[tk] = {**meta_por_tk.get(tk, {}), **v}

    radar_10_verdes = []
    vistos_10 = set()
    for idx, item_e1 in enumerate(e1_top10, 1):
        tk = normalizar_ticker(item_e1.get("ticker"))
        if not tk or tk in vistos_10 or tk in vetadas_total:
            continue
        vistos_10.add(tk)
        vivo = precios_vivo.get(tk, {})
        aux = meta_por_tk.get(tk, {})
        horiz = str(aux.get("horizonte") or aux.get("ventana_dias") or "2-5 días")
        dias_est = extraer_dias_ventana(horiz)
        p_ref = float(vivo.get("precio") or aux.get("precio_actual") or item_e1.get("precio_actual") or 0.0)
        var_24h = float(vivo.get("cambio_24h", aux.get("var_24h", item_e1.get("var_24h", 0.0))))
        vol_usdt = float(vivo.get("vol_usdt", aux.get("vol_usdt", item_e1.get("vol_usdt", 0.0))))
        blindaje = float(item_e1.get("blindaje_pct", aux.get("blindaje_e1", 78.0)))
        radar_10_verdes.append({
            "rank_cazador": idx,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "RESPALDO_VERDE_ACTIVO" if p_ref > 0 else "SIN_PRECIO",
            "aprobada_jefe": dias_est <= MAX_DIAS_MADURACION_VERDE and p_ref > 0,
            "horizonte": horiz,
            "dias_maduracion_est": dias_est,
            "dentro_7_dias": dias_est <= MAX_DIAS_MADURACION_VERDE,
            "precio_actual": p_ref,
            "stop_loss": round(p_ref * (1.0 + PISO_MINIMO_GANANCIA_NETA_PCT / 100.0), 8) if p_ref > 0 else 0.0,
            "tp1": round(p_ref * (1.0 + TP1_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0,
            "tp2": round(p_ref * (1.0 + TP2_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0,
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "blindaje": blindaje,
            "impulso_score": _puntaje_impulso_alza(var_24h, vol_usdt, blindaje),
        })

    for g in ganadoras_mercado:
        if len(radar_10_verdes) >= 10:
            break
        tk = normalizar_ticker(g.get("ticker"))
        if not tk or tk in vistos_10 or tk in vetadas_total:
            continue
        vistos_10.add(tk)
        p_ref = float(g.get("precio", 0.0))
        var_24h = float(g.get("cambio_24h", 0.0))
        vol_usdt = float(g.get("vol_usdt", 0.0))
        radar_10_verdes.append({
            "rank_cazador": len(radar_10_verdes) + 1,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "RESPALDO_VERDE_ACTIVO",
            "aprobada_jefe": True,
            "horizonte": "1-3 días",
            "dias_maduracion_est": 2.0,
            "dentro_7_dias": True,
            "precio_actual": p_ref,
            "stop_loss": round(p_ref * (1.0 + PISO_MINIMO_GANANCIA_NETA_PCT / 100.0), 8),
            "tp1": round(p_ref * (1.0 + TP1_VERDES_PCT / 100.0), 8),
            "tp2": round(p_ref * (1.0 + TP2_VERDES_PCT / 100.0), 8),
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "blindaje": 76.0,
            "impulso_score": _puntaje_impulso_alza(var_24h, vol_usdt, 76.0),
        })

    candidatas_verdes_unicas = [m for m in radar_10_verdes if m["precio_actual"] > 0]
    candidatas_verdes_unicas.sort(key=lambda x: (0 if x["dentro_7_dias"] else 1, -float(x["impulso_score"])))
    asignaciones_verdes = candidatas_verdes_unicas[:3]
    relevos_verdes = candidatas_verdes_unicas[3:6]
    tickers_asignados_verdes = {m["ticker"] for m in asignaciones_verdes}

    grupo_trader_verde = []
    for idx_t, t_nombre in enumerate(["TRADER_VERDE_1", "TRADER_VERDE_2", "TRADER_VERDE_3"]):
        rel_v = relevos_verdes[idx_t] if idx_t < len(relevos_verdes) else None
        relevo_v_txt = f"{rel_v['ticker']} @ {formatear_precio(rel_v['precio_actual'])}" if rel_v else "Respaldo Verde activo"
        if idx_t < len(asignaciones_verdes):
            mon = asignaciones_verdes[idx_t]
            p_e = mon["precio_actual"]
            p_a = float(precios_vivo.get(mon["ticker"], {}).get("precio") or p_e)
            grupo_trader_verde.append({
                "trader": t_nombre,
                "estado": "OPERANDO_ALZA_EN_VIVO",
                "ticker": mon["ticker"],
                "symbol": mon["symbol"],
                "horizonte": mon["horizonte"],
                "dias_maduracion_est": mon["dias_maduracion_est"],
                "precio_entrada": p_e,
                "precio_actual": p_a,
                "stop_loss": mon["stop_loss"],
                "tp1": mon["tp1"],
                "tp2": mon["tp2"],
                "var_24h": mon["var_24h"],
                "var_vs_entrada_pct": 0.0,
                "pnl_op_actual_usd": 0.0,
                "ganancia_op_tp1_usd": round(slot_usd * (TP1_VERDES_PCT / 100.0), 2),
                "siguiente_relevo": relevo_v_txt,
                "plan_salida": f"0-Pérdidas | Objetivo TP1 {formatear_precio(mon['tp1'])}",
                "asignacion_usd": slot_usd,
            })

    # Pool filtrado de Asistente + Jefe (2 pasos adelante desde respaldo)
    candidatas_rojas = []
    vistos_r = set()

    def _agregar_filtrada(tk_raw, p_gatillo_raw, score_raw, fase_raw, alin_raw, bb_raw, var_24h_raw, vol_raw, origen_txt, prioridad_fuente: int):
        tk = normalizar_ticker(tk_raw)
        if not tk or tk in vistos_r or tk in vetadas_total or tk in tickers_asignados_verdes:
            return
        vivo = precios_vivo.get(tk, {})
        p_vivo = float(vivo.get("precio") or p_gatillo_raw or 0.0)
        if p_vivo <= 0:
            return

        vistos_r.add(tk)
        p_gatillo = float(p_gatillo_raw or p_vivo)
        score = float(score_raw if score_raw is not None else 78.0)
        fase = str(fase_raw or "ROJO").upper()
        alin = str(alin_raw or "3/4")
        var_24h = float(vivo.get("cambio_24h", var_24h_raw if var_24h_raw is not None else 0.0))
        vol_usdt = float(vivo.get("vol_usdt", vol_raw if vol_raw is not None else 0.0))

        dist_pct = round(((p_vivo - p_gatillo) / p_gatillo) * 100.0, 2) if p_gatillo > 0 else 0.0
        en_pre_gatillo = abs(dist_pct) <= MAX_DIST_PRE_GATILLO_PCT
        rank_score = round(
            _puntaje_impulso_alza(var_24h, vol_usdt, score)
            + (10.0 if en_pre_gatillo else 0.0)
            + (5.0 if ("3/4" in alin or "4/4" in alin) else 0.0)
            + (prioridad_fuente * 3.0),
            2,
        )
        candidatas_rojas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": fase,
            "score_base": score,
            "rank_score": rank_score,
            "alineacion_5m": alin,
            "bb_1h": str(bb_raw or "Comprimida"),
            "precio_gatillo": p_gatillo,
            "precio_entrada": p_vivo,
            "precio_actual": p_vivo,
            "distancia_pre_gatillo_pct": dist_pct,
            "en_pre_gatillo": en_pre_gatillo,
            "estado_pre_gatillo": "PRE_GATILLO_LISTO" if en_pre_gatillo else "FILTRADA_EN_SEGUIMIENTO",
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "criterio_decision": f"{origen_txt} (Score {score:.1f}, 5m {alin})",
        })

    for r in e4_top10_mc:
        _agregar_filtrada(
            r.get("ticker"), r.get("precio_entrada"), r.get("score_final", 82.0),
            r.get("color", "ROJO"), r.get("alineacion_5m", "3/4"), r.get("bb_1h", "Comprimida"),
            r.get("var_24h", 0.0), r.get("vol_usdt", 0.0), "Pase Asistentes+Jefe", 3
        )
    for ex in candidatas_excel:
        _agregar_filtrada(
            ex.get("ticker"), ex.get("precio_entrada"), ex.get("score", 78.0),
            "ROJO", "3/4", "Respaldo", 0.0, 0.0, ex.get("origen", "Respaldo Maestro"), 2
        )
    for m in e1_top10:
        _agregar_filtrada(
            m.get("ticker"), m.get("precio_actual"), m.get("blindaje_pct", 76.0),
            "ROJO", "3/4", "Cazador", m.get("var_24h", 0.0), m.get("vol_usdt", 0.0), "Radar Cazador+Jefe", 1
        )
    for g in ganadoras_mercado:
        _agregar_filtrada(
            g.get("ticker"), g.get("precio"), 75.0,
            "ROJO", "3/4", "Impulso", g.get("cambio_24h", 0.0), g.get("vol_usdt", 0.0), "Flujo Validado+Jefe", 0
        )

    candidatas_rojas.sort(key=lambda x: (-float(x["rank_score"]), -float(x["vol_usdt"])))

    traders_rojos_nombres = ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]
    tickers_en_uso = {
        pos["ticker"] for pos in posiciones_activas.values()
        if isinstance(pos, dict) and pos.get("ticker")
    }

    def _tomar_siguiente_filtrada(excluir: set):
        for c in candidatas_rojas:
            if c["ticker"] not in excluir:
                return c
        return None

    # Evaluar operaciones en vivo, registrar máximos de subida, cerrar en ganancia y pasar a OBSERVACIÓN POST-CIERRE
    for r_nombre in traders_rojos_nombres:
        pos = posiciones_activas.get(r_nombre)
        if not isinstance(pos, dict) or not pos.get("ticker"):
            continue

        tk = pos["ticker"]
        p_ent = float(pos["precio_entrada"])
        cap_op = float(pos.get("capital_usd") or slot_usd)
        vivo = precios_vivo.get(tk, {})
        p_act = float(vivo.get("precio") or pos.get("precio_actual") or p_ent)
        p_max = max(float(pos.get("precio_maximo", p_ent)), p_act)
        p_min = min(float(pos.get("precio_minimo", p_ent)), p_act)

        var_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        max_subida_pct = round(((p_max - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        max_retroceso_pct = round(((p_min - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        retroceso_pico_pct = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0
        pnl_usd = round(cap_op * (var_pct / 100.0), 2)

        pos["precio_actual"] = p_act
        pos["precio_maximo"] = p_max
        pos["precio_minimo"] = p_min
        pos["max_subida_pct"] = max_subida_pct
        pos["max_retroceso_pct"] = max_retroceso_pct
        pos["var_vs_entrada_pct"] = var_pct
        pos["pnl_op_actual_usd"] = pnl_usd
        pos["ticks_vivo"] = int(pos.get("ticks_vivo", 1)) + 1

        motivo_cierre = ""
        if var_pct >= TP1_ROJAS_PCT:
            motivo_cierre = f"TAKE_PROFIT (+{var_pct:.2f}% | Pico +{max_subida_pct:.2f}%)"
        elif (
            max_subida_pct >= TRAILING_ACTIVACION_PCT
            and retroceso_pico_pct <= -TRAILING_RETROCESO_PCT
            and var_pct >= PISO_MINIMO_GANANCIA_NETA_PCT
            and pnl_usd > 0
        ):
            motivo_cierre = f"TRAILING_PROFIT (+{var_pct:.2f}% desde pico +{max_subida_pct:.2f}%)"

        if motivo_cierre:
            pnl_cerrado_sprint = round(pnl_cerrado_sprint + pnl_usd, 2)
            tickers_en_uso.discard(tk)
            posiciones_activas.pop(r_nombre, None)

            siguiente = _tomar_siguiente_filtrada(tickers_en_uso)
            rotada_a = siguiente["ticker"] if siguiente else "FILTRANDO_RESPALDO"
            id_op = f"{r_nombre}_{tk}_{ahora_dt.strftime('%Y%m%d%H%M%S')}"

            registro_cierre = {
                "id_operacion": id_op,
                "semana": semana_iso,
                "abierta_en": pos.get("abierta_en", ts_art),
                "cerrada_en": ts_art,
                "trader": r_nombre,
                "moneda": tk,
                "capital_operado_usd": cap_op,
                "precio_entrada": p_ent,
                "precio_maximo_subida": p_max,
                "max_subida_pct": max_subida_pct,
                "precio_salida": p_act,
                "rend_cobrado_pct": var_pct,
                "pnl_usd": pnl_usd,
                "ticks_duracion": pos["ticks_vivo"],
                "motivo": motivo_cierre,
                "rotada_a": rotada_a,
            }
            cierres_sprint.append(registro_cierre)

            # Pasar la moneda cerrada a OBSERVACIÓN POST-CIERRE para evaluar si sigue subiendo o baja
            obs_post_cierre.append({
                "id_operacion": id_op,
                "trader": r_nombre,
                "moneda": tk,
                "cerrada_en": ts_art,
                "cierre_epoch": ahora_dt.timestamp(),
                "precio_entrada_op": p_ent,
                "precio_salida": p_act,
                "rend_cobrado_pct": var_pct,
                "pnl_cobrado_usd": pnl_usd,
                "precio_actual_post": p_act,
                "precio_maximo_post": p_act,
                "precio_minimo_post": p_act,
                "var_actual_post_pct": 0.0,
                "max_subida_post_pct": 0.0,
                "max_bajada_post_pct": 0.0,
                "tendencia_post_cierre": "RECIEN_CERRADA_EN_OBSERVACION",
                "veredicto_ia_salida": "Monitoreando comportamiento tras salida...",
                "estado_observacion": "EN_OBSERVACION_ACTIVA",
                "horas_observada": 0.0,
                "ultima_revision_art": ts_art,
            })

            eventos_instantaneos.append(
                f"💰 <b>{r_nombre}</b> cerró <b>{tk}</b>: Entrada <code>{formatear_precio(p_ent)}</code> → "
                f"Pico <code>{formatear_precio(p_max)}</code> (+{max_subida_pct:.2f}%) → "
                f"Salida <code>{formatear_precio(p_act)}</code> (<b>+{pnl_usd:.2f} USD / +{var_pct:.2f}%</b>)\n"
                f"   ↳ Rotó al instante a <b>{rotada_a}</b> | <b>{tk}</b> pasó a 👁️ <b>Observación Post-Cierre IA</b>"
            )

    # Apertura inmediata sin pausa para cualquier trader libre
    cap_nuevo_slot = round((CAPITAL_BASE_USD + max(0.0, pnl_cerrado_sprint)) / 3.0, 2) if REINVERTIR_GANANCIA_SEMANAL else round(CAPITAL_BASE_USD / 3.0, 2)
    for r_nombre in traders_rojos_nombres:
        if r_nombre in posiciones_activas and posiciones_activas[r_nombre].get("ticker"):
            continue
        cand = _tomar_siguiente_filtrada(tickers_en_uso)
        if not cand:
            continue
        tk_new = cand["ticker"]
        p_new = float(cand["precio_entrada"])
        tickers_en_uso.add(tk_new)
        posiciones_activas[r_nombre] = {
            "trader": r_nombre,
            "ticker": tk_new,
            "symbol": f"{tk_new}USDT",
            "fase": cand["fase"],
            "score": cand["score_base"],
            "alineacion_5m": cand["alineacion_5m"],
            "bb_1h": cand["bb_1h"],
            "criterio_decision": cand["criterio_decision"],
            "precio_entrada": p_new,
            "precio_actual": p_new,
            "precio_maximo": p_new,
            "precio_minimo": p_new,
            "max_subida_pct": 0.0,
            "max_retroceso_pct": 0.0,
            "capital_usd": cap_nuevo_slot,
            "var_vs_entrada_pct": 0.0,
            "pnl_op_actual_usd": 0.0,
            "ticks_vivo": 1,
            "abierta_en": ts_art,
        }
        eventos_instantaneos.append(
            f"⚡ <b>{r_nombre}</b> entró en <b>{tk_new}</b> @ <code>{formatear_precio(p_new)}</code> (Respaldo Asistente+Jefe)"
        )

    # Asignar siempre 2 PASOS ADELANTE (Paso +1 en Mira y Paso +2 en Recámara)
    reservados_adelante = set(tickers_en_uso)
    grupo_trader_rojo = []
    top_3_rojas_out = []
    segunda_en_mira_out = []
    proximas_vistas_out = []

    for idx_r, r_nombre in enumerate(traders_rojos_nombres):
        paso1_mon = _tomar_siguiente_filtrada(reservados_adelante)
        if paso1_mon:
            reservados_adelante.add(paso1_mon["ticker"])
            segunda_en_mira_out.append(paso1_mon)
            relevo_txt = f"{paso1_mon['ticker']} @ {formatear_precio(paso1_mon['precio_entrada'])} (Paso +1 Pre-gatillo)"
        else:
            relevo_txt = "Asistente+Jefe preparando Paso +1"

        paso2_mon = _tomar_siguiente_filtrada(reservados_adelante)
        if paso2_mon:
            reservados_adelante.add(paso2_mon["ticker"])
            proximas_vistas_out.append(paso2_mon)
            proxima_vista_txt = f"{paso2_mon['ticker']} @ {formatear_precio(paso2_mon['precio_entrada'])} (Paso +2 Respaldo)"
        else:
            proxima_vista_txt = "Asistente+Jefe preparando Paso +2"

        pos = posiciones_activas.get(r_nombre)
        if isinstance(pos, dict) and pos.get("ticker"):
            tk = pos["ticker"]
            p_e = float(pos["precio_entrada"])
            p_a = float(pos["precio_actual"])
            p_m = float(pos.get("precio_maximo", p_e))
            max_sub_pct = float(pos.get("max_subida_pct", 0.0))
            cap_op = float(pos.get("capital_usd", slot_usd))

            piso_be_p = round(p_e * (1.0 + PISO_MINIMO_GANANCIA_NETA_PCT / 100.0), 8)
            tp1_p = round(p_e * (1.0 + TP1_ROJAS_PCT / 100.0), 8)
            tp2_p = round(p_e * (1.0 + TP2_ROJAS_PCT / 100.0), 8)
            var_vs_ent_pct = float(pos.get("var_vs_entrada_pct", 0.0))
            pnl_op_actual_usd = float(pos.get("pnl_op_actual_usd", 0.0))
            avance_tp1_pct = round(max(0.0, min(100.0, (var_vs_ent_pct / TP1_ROJAS_PCT) * 100.0)), 1) if TP1_ROJAS_PCT > 0 else 0.0

            if pnl_op_actual_usd > 0:
                estado_op = "EN_SUBIDA_ASEGURANDO"
            elif pnl_op_actual_usd < 0:
                estado_op = "CUSTODIA_0_PERDIDAS"
            else:
                estado_op = "OPERANDO_EN_VIVO"

            item_rojo = {
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": estado_op,
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "fase": pos.get("fase", "ROJO"),
                "score": float(pos.get("score", 80.0)),
                "alineacion_5m": pos.get("alineacion_5m", "3/4"),
                "bb_1h": pos.get("bb_1h", "Comprimida"),
                "criterio_decision": pos.get("criterio_decision", ""),
                "precio_entrada": p_e,
                "precio_actual": p_a,
                "precio_maximo": p_m,
                "max_subida_pct": max_sub_pct,
                "distancia_pre_gatillo_pct": var_vs_ent_pct,
                "stop_loss": piso_be_p,
                "tp1": tp1_p,
                "tp2": tp2_p,
                "plan_salida": _plan_salida_cero_perdidas(p_e, p_a, p_m, tp1_p, piso_be_p),
                "siguiente_relevo": relevo_txt,
                "segunda_en_mira": paso1_mon["ticker"] if paso1_mon else "—",
                "proxima_vista": proxima_vista_txt,
                "var_vs_entrada_pct": var_vs_ent_pct,
                "avance_tp1_pct": avance_tp1_pct,
                "alcanzo_tp1": p_a >= tp1_p,
                "alcanzo_tp2": p_a >= tp2_p,
                "alcance_ganadora_txt": f"Vivo {pnl_op_actual_usd:+.2f} USD ({var_vs_ent_pct:+.2f}% | Pico +{max_sub_pct:.2f}%) | Paso +1: {relevo_txt}",
                "asignacion_usd": cap_op,
                "ganancia_op_tp1_usd": round(cap_op * (TP1_ROJAS_PCT / 100.0), 2),
                "ganancia_op_tp2_usd": round(cap_op * (TP2_ROJAS_PCT / 100.0), 2),
                "pnl_op_actual_usd": pnl_op_actual_usd,
                "var_24h": float(precios_vivo.get(tk, {}).get("cambio_24h", 0.0)),
                "ciclos_abierta": int(pos.get("ticks_vivo", 1)),
            }
            grupo_trader_rojo.append(item_rojo)
            top_3_rojas_out.append(item_rojo)

    pnl_vivo_rojas = round(sum(float(t.get("pnl_op_actual_usd", 0.0)) for t in grupo_trader_rojo), 2)
    pnl_neto_semana = round(pnl_cerrado_sprint + pnl_vivo_rojas, 2)
    faltante_meta = round(max(0.0, META_SEMANAL_USD - pnl_neto_semana), 2)

    aprendizaje["pnl_cerrado_sprint_usd"] = pnl_cerrado_sprint
    aprendizaje["pnl_sprint_actual_usd"] = pnl_neto_semana
    aprendizaje["posiciones_activas_sprint"] = posiciones_activas
    aprendizaje["cierres_sprint"] = cierres_sprint[-300:]
    aprendizaje["monedas_en_observacion_post_cierre"] = obs_post_cierre[-120:]
    aprendizaje["trades_cerrados"] = len(cierres_sprint)
    aprendizaje["ganadoras"] = len(cierres_sprint)
    aprendizaje["perdedoras"] = 0

    calculadora = {
        "capital_base_usd": round(capital_activo, 2),
        "capital_por_trader_usd": round(capital_activo / 3.0, 2),
        "meta_semanal_usd": round(META_SEMANAL_USD, 2),
        "dias_sprint": DIAS_SPRINT_META,
        "ritmo_diario_usd": round(faltante_meta / max(1, DIAS_SPRINT_META), 2),
        "pnl_cerrado_sprint_usd": pnl_cerrado_sprint,
        "pnl_vivo_simulado_usd": pnl_vivo_rojas,
        "pnl_sprint_actual_usd": pnl_neto_semana,
        "faltante_para_meta_usd": faltante_meta,
        "meta_alcanzada": pnl_neto_semana >= META_SEMANAL_USD,
        "operaciones_meta_semana": OPERACIONES_SEMANALES_META,
        "operaciones_restantes": max(0, OPERACIONES_SEMANALES_META - len(cierres_sprint)),
    }

    mesa_limpia_verdes = [
        {
            "rank": m["rank_cazador"],
            "ticker": m["ticker"],
            "horizonte": m["horizonte"],
            "dias_est": m["dias_maduracion_est"],
            "aprobada_jefe": m["aprobada_jefe"],
            "motivo_jefe": m["estado_seguimiento"],
            "precio_ref": m["precio_actual"],
            "sl": m["stop_loss"],
            "tp1": m["tp1"],
            "var_24h": m["var_24h"],
            "blindaje": m["blindaje"],
        }
        for m in radar_10_verdes[:10]
    ]

    mesa_limpia_rojas = [
        {
            "rank": i + 1,
            "ticker": c["ticker"],
            "fase": c["fase"],
            "score": c["score_base"],
            "alineacion_5m": c["alineacion_5m"],
            "aprobada_jefe": True,
            "motivo_jefe": f"[{c['estado_pre_gatillo']}] {c['criterio_decision']}",
            "precio_ref": c["precio_entrada"],
            "var_24h": c["var_24h"],
        }
        for i, c in enumerate(candidatas_rojas[:12])
    ]

    salida = {
        "bot": "TRADER IA AUTÓNOMO BETA",
        "mercado": "BINANCE_SPOT",
        "version": "BETA-5.0-VIVO-POST-CIERRE-AI",
        "actualizado_art": ts_art,
        "semana": semana_iso,
        "poll_vivo_segundos": SEGUNDOS_POLL_VIVO,
        "intervalo_reporte_min": INTERVALO_REPORTE_MIN,
        "cero_perdidas_estricto": True,
        "monedas_vetadas_historial": sorted(list(vetadas_total))[:30],
        "monedas_ganadoras_vivo": ganadoras_mercado,
        "vineta_1_grupo_trader_verde": {
            "traders_count": 3,
            "radar_10_cazador_tactico": radar_10_verdes,
            "traders": grupo_trader_verde,
        },
        "vineta_2_grupo_trader_rojo": {
            "traders_count": 3,
            "cero_perdidas_estricto": True,
            "top_3_rojas": top_3_rojas_out,
            "segunda_en_mira_rojas": segunda_en_mira_out,
            "proximas_vistas_rojas": proximas_vistas_out,
            "traders": grupo_trader_rojo,
            "registro_perdidas_rojas": [],
        },
        "vineta_3_mesa_limpia_jefe": {
            "verdes": mesa_limpia_verdes,
            "rojas": mesa_limpia_rojas,
        },
        "vineta_4_aprendizaje_y_calculadora": {
            "aprendizaje": aprendizaje,
            "calculadora_meta": calculadora,
        },
        "vineta_5_ejecucion_pre_gatillo_y_ganancias": {
            "rol_trader": "Opera en vivo cada 5s sin parar; registra entrada, pico de subida, cierre y seguimiento post-cierre IA",
            "operaciones_rojas": [
                {
                    "trader": t["trader"],
                    "moneda": t["ticker"],
                    "pase_asistentes_jefe": t["criterio_decision"],
                    "entrada_pre_gatillo": t["precio_entrada"],
                    "precio_maximo_subida": t["precio_maximo"],
                    "max_subida_pct": t["max_subida_pct"],
                    "precio_actual": t["precio_actual"],
                    "distancia_pre_gatillo_pct": t["distancia_pre_gatillo_pct"],
                    "plan_salida": t["plan_salida"],
                    "siguiente_relevo": t["siguiente_relevo"],
                    "segunda_en_mira": t.get("segunda_en_mira", "—"),
                    "proxima_vista": t.get("proxima_vista", "—"),
                    "estado_seguimiento": t["estado"],
                    "alcance_ganadora": t["alcance_ganadora_txt"],
                    "ganancia_trader_tp1_usd": t["ganancia_op_tp1_usd"],
                    "ganancia_trader_tp2_usd": t["ganancia_op_tp2_usd"],
                    "pnl_actual_trader_usd": t["pnl_op_actual_usd"],
                }
                for t in grupo_trader_rojo
            ],
            "operaciones_verdes": [
                {
                    "trader": t["trader"],
                    "moneda": t["ticker"],
                    "entrada_ref": t["precio_entrada"],
                    "precio_actual": t["precio_actual"],
                    "plan_salida": t["plan_salida"],
                    "siguiente_relevo": t["siguiente_relevo"],
                    "estado_seguimiento": t["estado"],
                    "ganancia_trader_tp1_usd": t["ganancia_op_tp1_usd"],
                    "pnl_actual_trader_usd": t["pnl_op_actual_usd"],
                }
                for t in grupo_trader_verde
            ],
            "cierres_sprint": cierres_sprint,
            "monedas_en_observacion_post_cierre": obs_post_cierre,
            "total_perdidas_registradas": 0,
            "registro_perdidas": [],
        },
    }

    return salida, eventos_instantaneos


def registrar_aprendizaje_tick(aprendizaje: dict, salida: dict, registrar_obs: bool = False) -> dict:
    """
    Analiza tanto las operaciones activas como el comportamiento POST-CIERRE de las monedas vendidas
    para diagnosticar si las salidas fueron óptimas o tempranas y generar mejoras concretas.
    """
    ahora_dt = ahora_art()
    ts_art = salida.get("actualizado_art") or ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")

    operaciones_ai = dict(aprendizaje.get("operaciones_aprendizaje") or {})
    observaciones = list(aprendizaje.get("observaciones_ciclo") or [])
    stats_monedas = dict(aprendizaje.get("stats_por_moneda") or {})
    obs_post = list(aprendizaje.get("monedas_en_observacion_post_cierre") or [])

    for t in salida.get("vineta_2_grupo_trader_rojo", {}).get("traders", []):
        trader_id = str(t.get("trader") or "")
        tk = str(t.get("ticker") or "")
        if not tk or tk == "—":
            continue
        pnl_op = round(float(t.get("pnl_op_actual_usd", 0.0)), 2)
        operaciones_ai[trader_id] = {
            "fecha": fecha_hoy,
            "trader": trader_id,
            "moneda": tk,
            "entrada": float(t.get("precio_entrada", 0.0)),
            "precio_maximo_subida": float(t.get("precio_maximo", 0.0)),
            "max_subida_pct": float(t.get("max_subida_pct", 0.0)),
            "precio_actual": float(t.get("precio_actual", 0.0)),
            "pnl_actual_usd": pnl_op,
            "estado_op": t.get("estado", ""),
            "paso_1_mira": t.get("siguiente_relevo", ""),
            "paso_2_recamara": t.get("proxima_vista", ""),
            "actualizada_en": ts_art,
        }
        if registrar_obs:
            m_stat = stats_monedas.get(tk) or {"muestras": 0, "ciclos_positivos": 0, "ciclos_desvio": 0, "pnl_acum_usd": 0.0}
            m_stat["muestras"] = int(m_stat.get("muestras", 0)) + 1
            if pnl_op > 0:
                m_stat["ciclos_positivos"] = int(m_stat.get("ciclos_positivos", 0)) + 1
            elif pnl_op < 0:
                m_stat["ciclos_desvio"] = int(m_stat.get("ciclos_desvio", 0)) + 1
            m_stat["pnl_acum_usd"] = round(float(m_stat.get("pnl_acum_usd", 0.0)) + pnl_op, 2)
            stats_monedas[tk] = m_stat

            observaciones.append({
                "fecha": fecha_hoy,
                "ts_art": ts_art,
                "trader": trader_id,
                "moneda": tk,
                "estado": t.get("estado", ""),
                "entrada": float(t.get("precio_entrada", 0.0)),
                "max_subida_pct": float(t.get("max_subida_pct", 0.0)),
                "var_vs_entrada_pct": float(t.get("var_vs_entrada_pct", 0.0)),
                "pnl_usd": pnl_op,
                "relevo": t.get("siguiente_relevo", ""),
            })

    # Análisis IA de todas las monedas cerradas en observación post-cierre
    salidas_optimas = [o for o in obs_post if "OPTIMA" in str(o.get("veredicto_ia_salida", "")) or "ACERTADA" in str(o.get("veredicto_ia_salida", ""))]
    salidas_tempranas = [o for o in obs_post if "TEMPRANA" in str(o.get("veredicto_ia_salida", ""))]
    prom_subida_post = round(sum(float(o.get("max_subida_post_pct", 0.0)) for o in obs_post) / len(obs_post), 2) if obs_post else 0.0
    prom_bajada_post = round(sum(float(o.get("max_bajada_post_pct", 0.0)) for o in obs_post) / len(obs_post), 2) if obs_post else 0.0

    sugerencias = []
    if len(salidas_tempranas) > len(salidas_optimas) and len(obs_post) >= 2:
        sugerencias.append(
            f"IA Post-Cierre detectó {len(salidas_tempranas)} salidas tempranas (promedio +{prom_subida_post:.2f}% extra tras vender): ampliar Trailing Retroceso de {TRAILING_RETROCESO_PCT:.1f}% a {TRAILING_RETROCESO_PCT + 0.3:.1f}% o subir TP1 de {TP1_ROJAS_PCT:.1f}% a {TP1_ROJAS_PCT + 1.0:.1f}%."
        )
    elif len(salidas_optimas) >= 1:
        sugerencias.append(
            f"IA Post-Cierre confirma {len(salidas_optimas)} salidas óptimas (retroceso promedio posterior {prom_bajada_post:.2f}%): mantener Trailing activo en +{TRAILING_ACTIVACION_PCT:.1f}% / -{TRAILING_RETROCESO_PCT:.1f}%."
        )
    else:
        sugerencias.append(
            f"Vigilancia Post-Cierre activa ({len(obs_post)} monedas observadas): esperando muestra de cierres para recalibrar TP1 ({TP1_ROJAS_PCT:.1f}%) y Trailing ({TRAILING_ACTIVACION_PCT:.1f}%)."
        )

    sugerencias.append(
        "Asistente + Jefe mantienen 2 pasos adelante desde respaldo histórico con Tolerancia 0 Pérdidas activa."
    )

    aprendizaje.update({
        "actualizado_art": ts_art,
        "fecha_ultimo_ciclo": fecha_hoy,
        "total_observaciones": len(observaciones[-500:]),
        "operaciones_aprendizaje": operaciones_ai,
        "stats_por_moneda": stats_monedas,
        "observaciones_ciclo": observaciones[-500:],
        "diagnostico_ia_salidas": {
            "total_monedas_observadas": len(obs_post),
            "salidas_optimas_o_acertadas": len(salidas_optimas),
            "salidas_tempranas_siguio_subiendo": len(salidas_tempranas),
            "promedio_subida_post_cierre_pct": prom_subida_post,
            "promedio_bajada_post_cierre_pct": prom_bajada_post,
        },
        "sugerencias_mejora": sugerencias,
    })
    return aprendizaje


def generar_excel_beta(data: dict) -> str:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    fill_dark = PatternFill("solid", fgColor="0F172A")
    fill_sub = PatternFill("solid", fgColor="1E293B")
    fill_green = PatternFill("solid", fgColor="DCFCE7")
    fill_red = PatternFill("solid", fgColor="FEE2E2")
    fill_gold = PatternFill("solid", fgColor="FEF3C7")
    fill_blue = PatternFill("solid", fgColor="DBEAFE")

    font_title = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    font_hdr = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
    font_body = Font(name="Arial", size=9.5, color="0F172A")
    font_bold = Font(name="Arial", size=9.5, bold=True, color="0F172A")

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _hdr(ws, title, cols):
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
        ws["A1"] = title
        ws["A1"].fill, ws["A1"].font = fill_dark, font_title
        ws.row_dimensions[1].height = 24
        for idx, h in enumerate(cols, 1):
            c = ws.cell(3, idx, h)
            c.fill, c.font, c.border = fill_sub, font_hdr, border
            c.alignment = Alignment(horizontal="center", vertical="center")

    # HOJA 1: TRADERS VERDES
    ws1 = wb.create_sheet("1_GRUPO_TRADER_VERDE")
    c1 = ["Trader", "Estado", "Moneda", "Entrada ($)", "Actual ($)", "PnL Vivo ($)", "Piso 0-Pérdida ($)", "TP1 ($)", "Relevo", "Plan de Salida"]
    _hdr(ws1, f"VIÑETA 1A • 3 TRADERS VERDES EN ACCIÓN (RESPALDO FILTRADO) • {data['actualizado_art']}", c1)
    for r_i, t in enumerate(data["vineta_1_grupo_trader_verde"]["traders"], 4):
        vals = [t["trader"], t["estado"], t["ticker"], t["precio_entrada"], t["precio_actual"], t["pnl_op_actual_usd"], t["stop_loss"], t["tp1"], t["siguiente_relevo"], t["plan_salida"]]
        for c_i, v in enumerate(vals, 1):
            cell = ws1.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_green, border
            cell.font = font_bold if c_i in (1, 3, 6) else font_body

    start_radar = 9
    ws1.merge_cells(start_row=start_radar, start_column=1, end_row=start_radar, end_column=10)
    ws1.cell(start_radar, 1, "SEGUIMIENTO CONTINUO • 10 MONEDAS CAZADOR TÁCTICO").fill = fill_dark
    ws1.cell(start_radar, 1).font = font_title
    r_cols = ["#", "Moneda", "Estado Seguimiento", "Aprobada", "Horizonte", "Precio Actual ($)", "Piso ($)", "TP1 ($)", "Var 24h %", "Impulso"]
    for idx, h in enumerate(r_cols, 1):
        c = ws1.cell(start_radar + 1, idx, h)
        c.fill, c.font, c.border = fill_sub, font_hdr, border
    for idx_m, m in enumerate(data["vineta_1_grupo_trader_verde"]["radar_10_cazador_tactico"], start_radar + 2):
        vals = [m["rank_cazador"], m["ticker"], m["estado_seguimiento"], "SÍ" if m["aprobada_jefe"] else "NO", m["horizonte"], m["precio_actual"], m["stop_loss"], m["tp1"], round(float(m["var_24h"]) / 100.0, 4), m.get("impulso_score", m["blindaje"])]
        for c_i, v in enumerate(vals, 1):
            cell = ws1.cell(idx_m, c_i, v)
            cell.border, cell.font = border, font_bold if c_i == 2 else font_body
            if c_i == 9:
                cell.number_format = "+0.00%;-0.00%;0.00%"

    # HOJA 2: TRADERS ROJOS EN VIVO
    ws2 = wb.create_sheet("2_GRUPO_TRADER_ROJO")
    c2 = ["Trader", "Op #", "Estado", "Moneda", "Entrada Real ($)", "Pico Subida ($)", "Max Subida %", "Actual ($)", "Var Actual %", "TP1 ($)", "Ganancia TP1 ($)", "PnL Vivo ($)", "Paso +1 (2da en Mira)", "Paso +2 (Recámara)", "Plan de Salida"]
    _hdr(ws2, f"VIÑETA 2 • GRUPO TRADER ROJO EN VIVO (REGISTRO SUBIDA + 2 PASOS ADELANTE) • {data['actualizado_art']}", c2)
    for r_i, t in enumerate(data["vineta_2_grupo_trader_rojo"]["traders"], 4):
        vals = [
            t["trader"], t["ranking_opcion"], t["estado"], t["ticker"], t["precio_entrada"],
            t["precio_maximo"], t["max_subida_pct"], t["precio_actual"], t["var_vs_entrada_pct"],
            t["tp1"], t["ganancia_op_tp1_usd"], t["pnl_op_actual_usd"],
            t["siguiente_relevo"], t.get("proxima_vista", ""), t["plan_salida"]
        ]
        row_fill = fill_green if float(t["pnl_op_actual_usd"]) > 0 else fill_gold
        for c_i, v in enumerate(vals, 1):
            cell = ws2.cell(r_i, c_i, v)
            cell.fill, cell.border = row_fill, border
            cell.font = font_bold if c_i in (1, 4, 7, 12) else font_body

    # HOJA 3: MESA LIMPIA JEFE
    ws3 = wb.create_sheet("3_MESA_LIMPIA_JEFE")
    c3 = ["Rama", "Moneda", "Aprobada Jefe", "Precio Ref ($)", "Var 24h %", "Dictamen / Respaldo"]
    _hdr(ws3, "VIÑETA 3 • MESA LIMPIA FILTRADA (ASISTENTE + JEFE 2 PASOS ADELANTE)", c3)
    fila_idx = 4
    for v in data["vineta_3_mesa_limpia_jefe"]["verdes"]:
        vals = ["VERDE", v["ticker"], "SÍ" if v["aprobada_jefe"] else "NO", v["precio_ref"], round(float(v["var_24h"]) / 100.0, 4), v["motivo_jefe"]]
        for c_i, val in enumerate(vals, 1):
            cell = ws3.cell(fila_idx, c_i, val)
            cell.fill, cell.border, cell.font = fill_green, border, font_body
            if c_i == 5:
                cell.number_format = "+0.00%;-0.00%;0.00%"
        fila_idx += 1
    for r in data["vineta_3_mesa_limpia_jefe"]["rojas"]:
        vals = ["ROJO_FILTRADA", r["ticker"], "SÍ", r["precio_ref"], round(float(r["var_24h"]) / 100.0, 4), r["motivo_jefe"]]
        for c_i, val in enumerate(vals, 1):
            cell = ws3.cell(fila_idx, c_i, val)
            cell.fill, cell.border, cell.font = fill_red, border, font_body
            if c_i == 5:
                cell.number_format = "+0.00%;-0.00%;0.00%"
        fila_idx += 1

    # HOJA 4: APRENDIZAJE Y CALCULADORA
    ws4 = wb.create_sheet("4_APRENDIZAJE_CALCULADORA")
    c4 = ["Métrica / Parámetro IA", "Valor"]
    calc = data["vineta_4_aprendizaje_y_calculadora"]["calculadora_meta"]
    apr = data["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"]
    diag = apr.get("diagnostico_ia_salidas") or {}
    _hdr(ws4, f"VIÑETA 4 • CALCULADORA CONTINUA Y DIAGNÓSTICO IA DE SALIDAS • {data['actualizado_art']}", c4)
    filas_calc = [
        ("Modo Operación", f"EN VIVO CADA {SEGUNDOS_POLL_VIVO}s (Reporte cada {INTERVALO_REPORTE_MIN} min)"),
        ("Tolerancia Pérdidas", "0 PÉRDIDAS ESTRICTO (Solo cierra en positivo)"),
        ("Capital Base Activo ($)", calc["capital_base_usd"]),
        ("Capital por Trader ($)", calc["capital_por_trader_usd"]),
        ("Meta Referencia Semanal ($)", calc["meta_semanal_usd"]),
        ("Ganancia Cobrada Cerrada ($)", calc["pnl_cerrado_sprint_usd"]),
        ("PnL Flotante en Vivo ($)", calc["pnl_vivo_simulado_usd"]),
        ("Ganancia Neta Semana ($)", calc["pnl_sprint_actual_usd"]),
        ("Faltante para Meta ($)", calc["faltante_para_meta_usd"]),
        ("Operaciones Ganadoras Cerradas", apr.get("trades_cerrados", 0)),
        ("Monedas en Observación Post-Cierre", diag.get("total_monedas_observadas", 0)),
        ("Salidas Óptimas / Acertadas (IA)", diag.get("salidas_optimas_o_acertadas", 0)),
        ("Salidas Tempranas - Siguió Subiendo (IA)", diag.get("salidas_tempranas_siguio_subiendo", 0)),
        ("Prom. Subida Extra Post-Cierre (%)", f"{diag.get('promedio_subida_post_cierre_pct', 0.0):+.2f}%"),
        ("Prom. Caída Evitada Post-Cierre (%)", f"{diag.get('promedio_bajada_post_cierre_pct', 0.0):+.2f}%"),
        ("Sugerencia Principal IA", (apr.get("sugerencias_mejora") or [""])[0]),
    ]
    for r_i, (k, v) in enumerate(filas_calc, 4):
        ck = ws4.cell(r_i, 1, k)
        cv = ws4.cell(r_i, 2, v)
        ck.fill, cv.fill = fill_gold, fill_gold
        ck.border, cv.border = border, border
        ck.font, cv.font = font_bold, font_body

    # HOJA 5: EJECUCIÓN E HISTORIAL COMPLETO DE CIERRES
    ws5 = wb.create_sheet("5_EJECUCION_PRE_GATILLO")
    c5 = ["Hora Cierre", "Trader", "Moneda", "Entrada ($)", "Pico Subida ($)", "Max Subida %", "Salida ($)", "% Cobrado", "Ganancia ($)", "Motivo y Rotación"]
    _hdr(ws5, "VIÑETA 5 • HISTORIAL COMPLETO DE OPERACIONES CERRADAS (ENTRADA, PICO SUBIDA, SALIDA Y ROTACIÓN)", c5)
    cierres = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"].get("cierres_sprint") or []
    if cierres:
        for idx_c, c in enumerate(reversed(cierres), 4):
            vals_c = [
                c.get("cerrada_en", ""), c.get("trader", ""), c.get("moneda", ""),
                c.get("precio_entrada", c.get("entrada", 0.0)),
                c.get("precio_maximo_subida", 0.0),
                c.get("max_subida_pct", 0.0),
                c.get("precio_salida", c.get("salida", 0.0)),
                c.get("rend_cobrado_pct", c.get("rend_pct", 0.0)),
                c.get("pnl_usd", 0.0),
                f"{c.get('motivo', '')} -> Rotó a {c.get('rotada_a', '')}",
            ]
            for c_i, v in enumerate(vals_c, 1):
                cell = ws5.cell(idx_c, c_i, v)
                cell.fill, cell.border = fill_green, border
                cell.font = font_bold if c_i in (2, 3, 8, 9) else font_body
    else:
        ws5.cell(4, 1, "Operaciones activas en vivo; aún sin cierres registrados en esta semana.")

    # HOJA 6: OBSERVACIÓN POST-CIERRE Y APRENDIZAJE IA
    ws6 = wb.create_sheet("6_OBSERVACION_POST_CIERRE")
    c6 = [
        "Hora Cierre", "Trader", "Moneda", "Entrada Op ($)", "Precio Salida ($)", "% Cobrado",
        "Ganancia ($)", "Precio Vivo Post ($)", "Pico Post-Cierre ($)", "Max Subida Post %",
        "Max Bajada Post %", "Tendencia Post-Cierre", "Veredicto IA de Mejora"
    ]
    _hdr(ws6, "VIÑETA 6 • VIGILANCIA POST-CIERRE EN VIVO (¿SIGUIÓ SUBIENDO O CAYÓ?) • ANÁLISIS IA", c6)
    obs_list = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"].get("monedas_en_observacion_post_cierre") or []
    if obs_list:
        for idx_o, o in enumerate(reversed(obs_list), 4):
            vals_o = [
                o.get("cerrada_en", ""), o.get("trader", ""), o.get("moneda", ""),
                o.get("precio_entrada_op", 0.0), o.get("precio_salida", 0.0), o.get("rend_cobrado_pct", 0.0),
                o.get("pnl_cobrado_usd", 0.0), o.get("precio_actual_post", 0.0), o.get("precio_maximo_post", 0.0),
                o.get("max_subida_post_pct", 0.0), o.get("max_bajada_post_pct", 0.0),
                o.get("tendencia_post_cierre", ""), o.get("veredicto_ia_salida", "")
            ]
            es_temprana = "TEMPRANA" in str(o.get("veredicto_ia_salida", ""))
            row_fill = fill_gold if es_temprana else fill_blue
            for c_i, v in enumerate(vals_o, 1):
                cell = ws6.cell(idx_o, c_i, v)
                cell.fill, cell.border = row_fill, border
                cell.font = font_bold if c_i in (2, 3, 12, 13) else font_body
    else:
        ws6.cell(4, 1, "Aún no hay monedas cerradas en observación; al cerrarse la primera operación comenzará su seguimiento aquí.")

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=12)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(58, max(13, max_len + 3))

    wb.save(EXCEL_SALIDA_BETA)
    return EXCEL_SALIDA_BETA


def enviar_telegram(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not texto:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": int(TELEGRAM_TOPIC_ID),
        "text": texto[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    try:
        res = HTTP_SESSION.post(url, json=payload, timeout=15).json()
        if not res.get("ok"):
            print(f"⚠️ Error Telegram: {res.get('description')}")
    except Exception as e:
        print(f"⚠️ Error enviando mensaje a Telegram: {e}")


def enviar_telegram_documento(ruta: str, caption: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not os.path.exists(ruta):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    data = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": int(TELEGRAM_TOPIC_ID),
        "caption": caption[:1020],
        "parse_mode": "HTML",
    }
    try:
        with open(ruta, "rb") as doc:
            res = HTTP_SESSION.post(url, data=data, files={"document": doc}, timeout=25).json()
            if not res.get("ok"):
                print(f"⚠️ Error enviando Excel a Telegram: {res.get('description')}")
    except Exception as e:
        print(f"⚠️ Error adjuntando Excel a Telegram: {e}")


def construir_resumen_10m(data: dict) -> str:
    ts = data.get("actualizado_art", "")
    calc = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("calculadora_meta", {})
    apr = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("aprendizaje", {})
    v2 = data.get("vineta_2_grupo_trader_rojo", {}).get("traders", [])
    obs_post = data.get("vineta_5_ejecucion_pre_gatillo_y_ganancias", {}).get("monedas_en_observacion_post_cierre") or []

    meta_usd = float(calc.get("meta_semanal_usd", META_SEMANAL_USD))
    cerrado_usd = round(float(calc.get("pnl_cerrado_sprint_usd", 0.0)), 2)
    flotante_usd = round(float(calc.get("pnl_vivo_simulado_usd", 0.0)), 2)
    ganancia_actual_usd = round(float(calc.get("pnl_sprint_actual_usd", 0.0)), 2)
    faltante_usd = round(max(0.0, meta_usd - ganancia_actual_usd), 2)

    lineas_traders = []
    for t in v2[:3]:
        nombre = html.escape(str(t.get("trader") or "TRADER_ROJO"))
        tk = str(t.get("ticker") or "—")
        paso1 = html.escape(str(t.get("siguiente_relevo") or "—"))
        paso2 = html.escape(str(t.get("proxima_vista") or "—"))
        p_ent = formatear_precio(float(t.get("precio_entrada", 0.0)))
        p_act = formatear_precio(float(t.get("precio_actual", 0.0)))
        max_sub = round(float(t.get("max_subida_pct", 0.0)), 2)
        pnl_op = round(float(t.get("pnl_op_actual_usd", 0.0)), 2)
        var_pct = round(float(t.get("var_vs_entrada_pct", 0.0)), 2)

        lineas_traders.append(
            f"• <b>{nombre}</b> (<code>{html.escape(tk)}</code>): "
            f"Ent <code>{html.escape(p_ent)}</code> → Vivo <code>{html.escape(p_act)}</code> (Pico +{max_sub:.2f}%) | "
            f"PnL: <b>{pnl_op:+.2f} USD</b> ({var_pct:+.2f}%)\n"
            f"   ↳ Paso +1: <code>{paso1}</code> | Paso +2: <code>{paso2}</code>"
        )

    cuerpo_traders = "\n".join(lineas_traders) if lineas_traders else "• Cargando monedas filtradas..."

    bloque_obs = ""
    if obs_post:
        ultimas_obs = obs_post[-3:]
        lineas_obs = [
            f"• <code>{html.escape(o['moneda'])}</code> (cobrado +{o['rend_cobrado_pct']:.2f}%): "
            f"post-cierre <b>{o['var_actual_post_pct']:+.2f}%</b> (pico +{o['max_subida_post_pct']:.2f}%) → {html.escape(o['veredicto_ia_salida'])}"
            for o in reversed(ultimas_obs)
        ]
        bloque_obs = "\n\n👁️ <b>Observación Post-Cierre IA (últimas salidas):</b>\n" + "\n".join(lineas_obs)

    estado_meta = (
        "🏆 <b>META SEMANAL SUPERADA:</b> Sigue operando y sumando sin parar."
        if ganancia_actual_usd >= meta_usd
        else f"🎯 Falta para meta ({meta_usd:.0f} USD): <b>{faltante_usd:.2f} USD</b>"
    )

    return (
        f"📡 <b>REPORTE CADA {INTERVALO_REPORTE_MIN} MIN • TRADER EN VIVO (24/7)</b> • <code>{html.escape(ts)}</code>\n"
        f"💰 Ganancia neta: <b>{ganancia_actual_usd:+.2f} USD</b> (Cobrado: <b>+{cerrado_usd:.2f}</b> | Vivo: <b>{flotante_usd:+.2f}</b>)\n"
        f"{estado_meta}\n\n"
        f"🔴 <b>Traders en vivo (Asistente + Jefe 2 pasos adelante):</b>\n"
        f"{cuerpo_traders}"
        f"{bloque_obs}\n\n"
        f"🛡️ <b>Tolerancia 0 Pérdidas activa</b> | Cierres ganadores: <b>{apr.get('trades_cerrados', 0)}</b>"
    )


def generar_y_enviar_reporte_diario(data: dict, aprendizaje: dict, enviar_tg: bool = False) -> dict:
    ahora_dt = ahora_art()
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")
    ts_art = data.get("actualizado_art") or ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    calc = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("calculadora_meta", {})
    diag = aprendizaje.get("diagnostico_ia_salidas") or {}
    cierres_hoy = [c for c in (aprendizaje.get("cierres_sprint") or []) if str(c.get("cerrada_en", "")).startswith(fecha_hoy)]
    sugerencias = aprendizaje.get("sugerencias_mejora") or []

    reporte_diario = {
        "fecha": fecha_hoy,
        "actualizado_art": ts_art,
        "meta_sprint_usd": float(calc.get("meta_semanal_usd", META_SEMANAL_USD)),
        "pnl_cerrado_usd": float(calc.get("pnl_cerrado_sprint_usd", 0.0)),
        "pnl_vivo_actual_usd": float(calc.get("pnl_sprint_actual_usd", 0.0)),
        "cierres_ganadores_hoy": len(cierres_hoy),
        "diagnostico_ia_salidas": diag,
        "sugerencias_mejora": sugerencias,
    }

    try:
        with open(JSON_DIARIO_BETA, "w", encoding="utf-8") as f:
            json.dump(reporte_diario, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando reporte diario: {e}")

    if enviar_tg:
        sug_txt = "\n".join(f"• {html.escape(s)}" for s in sugerencias)
        msg = (
            f"📘 <b>REPORTE DIARIO IA • TRADER IA BETA</b> ({html.escape(fecha_hoy)})\n"
            f"💰 Cobrado acumulado: <b>+{reporte_diario['pnl_cerrado_usd']:.2f} USD</b> | "
            f"Neto semana: <b>{reporte_diario['pnl_vivo_actual_usd']:+.2f} USD</b>\n"
            f"✅ Cierres ganadores hoy: <b>{len(cierres_hoy)}</b> | "
            f"Salidas óptimas: <b>{diag.get('salidas_optimas_o_acertadas', 0)}</b> | "
            f"Salidas tempranas: <b>{diag.get('salidas_tempranas_siguio_subiendo', 0)}</b>\n\n"
            f"🧠 <b>Análisis de Mejora IA:</b>\n{sug_txt}"
        )
        enviar_telegram(msg)

    return reporte_diario


def guardar_archivos_estado(salida: dict, aprendizaje: dict) -> str:
    try:
        with open(JSON_ESTADO_BETA, "w", encoding="utf-8") as f:
            json.dump(salida, f, ensure_ascii=False, indent=2)
        with open(JSON_APRENDIZAJE_BETA, "w", encoding="utf-8") as f:
            json.dump(aprendizaje, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando JSONs: {e}")
    return generar_excel_beta(salida)


def main():
    inicio = ahora_art()
    print(f"🚀 INICIANDO TRADER IA AUTÓNOMO BETA V5.0 (VIVO CADA {SEGUNDOS_POLL_VIVO}s | REPORTE CADA {INTERVALO_REPORTE_MIN}m) - {inicio.strftime('%Y-%m-%d %H:%M:%S')} ART")

    aprendizaje_previo = cargar_json(JSON_APRENDIZAJE_BETA)
    aprendizaje = inicializar_estado_aprendizaje(aprendizaje_previo)

    cerebro = cargar_json(JSON_CEREBRO_CENTRAL)
    estado_mc = cargar_json(JSON_ESTADO_CENTRAL)
    pool_verde_json = cargar_json(JSON_POOL_VERDE)
    candidatas_excel, monedas_vetadas = cargar_respaldo_excel_maestro()

    fin_sesion = time.time() + (DURACION_SESION_MIN * 60 if MODO_CONTINUO_VIVO else 0)
    ultimo_bloque_10m = -1
    ultima_hora_excel = -1
    ultimo_dia_diario = ""
    primera_vuelta = True

    while True:
        ciclo_ts = time.time()
        ahora = ahora_art()

        precios_vivo = obtener_precios_spot()
        if precios_vivo:
            salida, eventos_vivo = ejecutar_ciclo_en_vivo(
                cerebro=cerebro,
                estado_mc=estado_mc,
                pool_verde_json=pool_verde_json,
                candidatas_excel=candidatas_excel,
                monedas_vetadas=monedas_vetadas,
                precios_vivo=precios_vivo,
                aprendizaje=aprendizaje,
            )

            bloque_10m_actual = (ahora.hour * 6) + (ahora.minute // INTERVALO_REPORTE_MIN)
            toca_reporte_10m = (bloque_10m_actual != ultimo_bloque_10m)

            aprendizaje = registrar_aprendizaje_tick(aprendizaje, salida, registrar_obs=toca_reporte_10m)
            salida["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"] = aprendizaje

            if eventos_vivo:
                ruta_xl = guardar_archivos_estado(salida, aprendizaje)
                enviar_telegram("⚡ <b>EJECUCIÓN EN VIVO • TRADER IA BETA</b>\n" + "\n".join(eventos_vivo))

            if toca_reporte_10m:
                ultimo_bloque_10m = bloque_10m_actual
                ruta_xl = guardar_archivos_estado(salida, aprendizaje)
                enviar_telegram(construir_resumen_10m(salida))

                toca_excel = (ahora.minute < INTERVALO_REPORTE_MIN and ahora.hour != ultima_hora_excel) or (
                    primera_vuelta and (ENVIAR_EXCEL_AHORA or ENVIAR_EXCEL_CADA_CORRIDA)
                )
                if toca_excel:
                    ultima_hora_excel = ahora.hour
                    enviar_telegram_documento(
                        ruta_xl,
                        f"📊 <b>{html.escape(EXCEL_SALIDA_BETA)}</b> • Operación en vivo + Post-Cierre IA ({salida['actualizado_art']})."
                    )

                hoy_str = ahora.strftime("%Y-%m-%d")
                toca_diario = (ahora.hour >= 22 and hoy_str != ultimo_dia_diario) or (primera_vuelta and ENVIAR_REPORTE_DIARIO)
                generar_y_enviar_reporte_diario(salida, aprendizaje, enviar_tg=toca_diario)
                if toca_diario:
                    ultimo_dia_diario = hoy_str

            primera_vuelta = False

        if not MODO_CONTINUO_VIVO or time.time() >= fin_sesion:
            break

        if ahora.minute % 5 == 0 and ahora.second < SEGUNDOS_POLL_VIVO:
            cerebro = cargar_json(JSON_CEREBRO_CENTRAL) or cerebro
            estado_mc = cargar_json(JSON_ESTADO_CENTRAL) or estado_mc
            pool_verde_json = cargar_json(JSON_POOL_VERDE) or pool_verde_json

        espera = max(1.0, SEGUNDOS_POLL_VIVO - (time.time() - ciclo_ts))
        time.sleep(espera)

    print(f"✅ Sesión en vivo finalizada ({ahora_art().strftime('%Y-%m-%d %H:%M:%S')} ART).")


if __name__ == "__main__":
    main()
