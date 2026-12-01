import os
import json
import time
import html
import statistics
import calendar
import requests
from datetime import datetime, timezone, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from google import genai

# ==============================================================================
# CONFIGURACIÓN Y VARIABLES DE ENTORNO
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
# Topic específico para Monedas Ganadoras (configurable por secret/env)
TELEGRAM_TOPIC_ID = (
    os.getenv("TOPIC_ID_GANADORAS")
    or os.getenv("TELEGRAM_TOPIC_GANADORAS")
    or os.getenv("TOPIC_GANADORAS")
    or ""
).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()

TELEGRAM_API_BASE = "https://" + "api.telegram.org/bot"
BINANCE_API_BASES = [
    "https://" + "api.binance.com",
    "https://" + "data-api.binance.vision"
]

# Archivos compartidos de la cadena de bots
HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
HISTORIAL_PERLAS_FILE = "historial_perlas.json"
DATOS_PRE_EXPLOSION_FILE = "datos_pre_explosion_ia.json"
REPORTE_IA_GANADORAS_FILE = "reporte_ia_ganadoras.json"
PARAMETROS_AUDITORIA_FILE = "parametros_trading_auditoria.json"
EXCEL_GANADORAS_FILE = "AUDITORIA_VERDE_GANADORAS.xlsx"

# Parámetros de auditoría
TOP_GANADORAS_DIA = 20
UMBRAL_GANADORA_PCT = 5.0          # Subida mínima diaria para entrar al Top Ganadoras auditado
VENTANA_MADURACION_DIAS = 10       # Ventana estándar de maduración Radar -> Ganadora (<=10d)
VOLUMEN_MINIMO_USDT = 1_500_000.0  # Liquidez mínima 24h en Binance Spot

TOKENS_NO_CRIPTO_EXACTOS = {
    "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "USDP", "DAI", "EUR", "AEUR", "EURI",
    "USD1", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "PAXG", "XAUT", "WBTC", "WBETH",
    "SOXLB", "SOXSB", "FLNCB", "ASTSB", "TSLAB", "NVDAB", "AAPLB", "COINB",
    "KORUB", "SKHYB", "SNXXB", "MSTRB", "GBP", "TRY", "BRL", "ARS"
}
SUFIJOS_APALANCADOS = ("UP", "DOWN", "BULL", "BEAR")
MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-2.0-flash"]

MESES_ES = {
    1: "ENERO", 2: "FEBRERO", 3: "MARZO", 4: "ABRIL",
    5: "MAYO", 6: "JUNIO", 7: "JULIO", 8: "AGOSTO",
    9: "SEPTIEMBRE", 10: "OCTUBRE", 11: "NOVIEMBRE", 12: "DICIEMBRE"
}
DIAS_SEMANA_ES = {
    0: "LUNES", 1: "MARTES", 2: "MIERCOLES", 3: "JUEVES",
    4: "VIERNES", 5: "SABADO", 6: "DOMINGO"
}


# ==============================================================================
# UTILIDADES GENERALES Y BINANCE
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def safe_float(val, default=0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    try:
        out = float(val)
        return out if out == out else float(default)
    except Exception:
        return float(default)


def safe_int(val, default=0) -> int:
    if val is None or isinstance(val, bool):
        return int(default)
    try:
        return int(float(val))
    except Exception:
        return int(default)


def normalizar_symbol(raw_sym) -> str:
    s = str(raw_sym or "").upper().strip().replace("/", "").replace("-", "").replace("_", "")
    if not s:
        return ""
    if not s.endswith("USDT"):
        s = f"{s}USDT"
    return s


def ticker_base(sym: str) -> str:
    s = normalizar_symbol(sym)
    return s[:-4] if s.endswith("USDT") else s


def es_cripto_spot_valida(base_asset: str) -> bool:
    b = str(base_asset or "").upper().strip()
    if b.endswith("USDT"):
        b = b[:-4]
    if not b or b in TOKENS_NO_CRIPTO_EXACTOS:
        return False
    if b.endswith(SUFIJOS_APALANCADOS):
        return False
    return True


def formatear_precio(p) -> str:
    v = safe_float(p, 0.0)
    if v <= 0:
        return "$0.00"
    if v >= 100:
        return f"${v:,.2f}"
    if v >= 1.0:
        return f"${v:.4f}"
    if v >= 0.01:
        return f"${v:.5f}"
    if v >= 0.0001:
        return f"${v:.6f}"
    return f"${v:.8f}"


def cargar_json_seguro(ruta: str) -> dict:
    if not os.path.exists(ruta):
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def guardar_json_seguro(ruta: str, payload: dict):
    try:
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando {ruta}: {e}")


def crear_sesion_binance() -> requests.Session:
    s = requests.Session()
    adapter = requests.adapters.HTTPAdapter(pool_connections=16, pool_maxsize=16, max_retries=2)
    s.mount("https://", adapter)
    s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json", "Cache-Control": "no-cache"})
    return s


def binance_get_json(session: requests.Session, endpoint: str, params=None, timeout=10):
    params = params or {}
    for base_url in BINANCE_API_BASES:
        try:
            r = session.get(f"{base_url}/api/v3/{endpoint}", params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
        except Exception:
            continue
    return None


def obtener_mercado_binance(session: requests.Session) -> dict:
    raw = binance_get_json(session, "ticker/24hr", timeout=15)
    if not isinstance(raw, list):
        return {}
    mapa = {}
    for t in raw:
        sym = str(t.get("symbol", "")).upper().strip()
        if not sym.endswith("USDT"):
            continue
        base = sym[:-4]
        if not es_cripto_spot_valida(base):
            continue
        try:
            p_act = float(t["lastPrice"])
            p_open = float(t.get("openPrice") or p_act)
            chg_24h = float(t["priceChangePercent"])
            vol_24h = float(t["quoteVolume"])
            if p_act <= 0:
                continue
            mapa[sym] = {
                "symbol": sym,
                "base": base,
                "precio": p_act,
                "open_24h": p_open,
                "cambio_24h": chg_24h,
                "vol_24h": vol_24h,
                "high": float(t.get("highPrice") or p_act),
                "low": float(t.get("lowPrice") or p_act)
            }
        except Exception:
            continue
    return mapa


def obtener_vela_diaria_hoy(session: requests.Session, symbol: str, fallback_open: float, fallback_close: float) -> tuple:
    """Obtiene apertura (Base 0%) y cierre/actual de la vela 1D actual."""
    k = binance_get_json(session, "klines", {"symbol": symbol, "interval": "1d", "limit": 1}, timeout=6)
    if isinstance(k, list) and k:
        try:
            p_base = float(k[-1][1])
            p_act = float(k[-1][4])
            if p_base > 0 and p_act > 0:
                pct = ((p_act - p_base) / p_base) * 100.0
                return p_base, p_act, round(pct, 2)
        except Exception:
            pass
    pct_fb = ((fallback_close - fallback_open) / fallback_open) * 100.0 if fallback_open > 0 else 0.0
    return fallback_open, fallback_close, round(pct_fb, 2)


# ==============================================================================
# PASO 1: HIDRATACIÓN DE HISTORIAL Y DETECCIÓN DE GANADORAS DEL DÍA
# ==============================================================================
def cargar_historial_ganadoras() -> dict:
    data = cargar_json_seguro(HISTORIAL_GANADORAS_FILE)
    if not isinstance(data.get("dias"), dict):
        data["dias"] = {}
    if not isinstance(data.get("registro_verdes"), dict):
        data["registro_verdes"] = {}
    return data


def actualizar_ganadoras_del_dia(session: requests.Session, mapa_mkt: dict, hist: dict, dt_hoy: datetime) -> list:
    fecha_hoy = dt_hoy.strftime("%Y-%m-%d")
    candidatas = [
        m for m in mapa_mkt.values()
        if m["vol_24h"] >= VOLUMEN_MINIMO_USDT and m["cambio_24h"] >= UMBRAL_GANADORA_PCT
    ]
    candidatas.sort(key=lambda x: x["cambio_24h"], reverse=True)
    top_cand = candidatas[:TOP_GANADORAS_DIA]

    lista_dia = []
    for idx, m in enumerate(top_cand, start=1):
        sym = m["symbol"]
        p_base, p_act, pct_subida = obtener_vela_diaria_hoy(session, sym, m["open_24h"], m["precio"])
        # Usar el mayor entre variación de vela diaria y 24h rolling para no perder pumps intradía
        pct_final = round(max(pct_subida, m["cambio_24h"]), 2)
        if p_base <= 0:
            p_base = round(p_act / (1.0 + (pct_final / 100.0)), 8) if pct_final > -99 else p_act

        item_dia = {
            "rank": idx,
            "symbol": sym,
            "ticker": m["base"],
            "base_0": p_base,
            "precio_actual": p_act,
            "subida_pct": pct_final,
            "vol_24h": round(m["vol_24h"], 2)
        }
        lista_dia.append(item_dia)

        # Actualizar registro_verdes para interoperabilidad con bot_pre_explosion y gestor semanal
        reg = hist["registro_verdes"].setdefault(sym, {
            "symbol": sym,
            "ticker": m["base"],
            "fecha_deteccion": fecha_hoy,
            "precio_entrada": p_base,
            "precio_verde": p_base,
            "estado": "GANADORA",
            "veces_ganadora": 0,
            "max_ganancia_pct": 0.0
        })
        reg["precio_actual"] = p_act
        reg["ultima_ganadora"] = fecha_hoy
        reg["estado"] = "GANADORA"
        reg["ganancia_pct"] = pct_final
        reg["max_ganancia_pct"] = round(max(safe_float(reg.get("max_ganancia_pct", 0.0)), pct_final), 2)

    # Mezclar con registros previos del mismo día si ya existían en ejecuciones anteriores
    previos_hoy = {normalizar_symbol(x.get("symbol", "")): x for x in hist["dias"].get(fecha_hoy, []) if isinstance(x, dict)}
    for item in lista_dia:
        sym = item["symbol"]
        if sym in previos_hoy:
            prev = previos_hoy[sym]
            if safe_float(prev.get("subida_pct", 0)) > item["subida_pct"]:
                item["subida_pct"] = safe_float(prev["subida_pct"])
                item["precio_actual"] = max(item["precio_actual"], safe_float(prev.get("precio_actual", 0)))
        previos_hoy[sym] = item

    consolidado_hoy = sorted(previos_hoy.values(), key=lambda x: safe_float(x.get("subida_pct", 0)), reverse=True)[:TOP_GANADORAS_DIA]
    for i, it in enumerate(consolidado_hoy, start=1):
        it["rank"] = i

    hist["dias"][fecha_hoy] = consolidado_hoy
    hist["actualizado_art"] = dt_hoy.strftime("%Y-%m-%d %H:%M:%S ART")
    return consolidado_hoy


# ==============================================================================
# PASO 2: CRUCE RADAR PRE-EXPLOSIÓN -> MONEDAS GANADORAS + REINCIDENCIA MENSUAL
# ==============================================================================
def cargar_senales_radar() -> dict:
    """Unifica señales de datos_pre_explosion_ia.json, historial_perlas.json y registro_verdes."""
    senales = {}

    def _absorber(fuente: dict, cat_default="🟢 VERDE"):
        if not isinstance(fuente, dict):
            return
        for k, v in fuente.items():
            sym = normalizar_symbol(k)
            if not sym.endswith("USDT") or not es_cripto_spot_valida(sym) or not isinstance(v, dict):
                continue
            fecha_r = str(v.get("fecha_deteccion") or v.get("fecha_radar") or v.get("fecha") or "")[:10]
            precio_r = safe_float(v.get("precio_ref") or v.get("precio_verde") or v.get("precio_entrada") or v.get("precio_radar"), 0.0)
            sem = str(v.get("semaforo") or v.get("categoria") or cat_default).upper()
            if "ROJO" in sem:
                cat = "🔴 ROJO"
            elif "AMARILLO" in sem:
                cat = "🟡 AMARILLO"
            else:
                cat = "🟢 VERDE"
            sec = v.get("secuencia_colores") or v.get("historial_colores") or []
            if sym not in senales:
                senales[sym] = {
                    "symbol": sym,
                    "ticker": ticker_base(sym),
                    "categoria": cat,
                    "fecha_radar": fecha_r,
                    "precio_radar": precio_r,
                    "secuencia_colores": sec if isinstance(sec, list) else []
                }
            else:
                if fecha_r and (not senales[sym]["fecha_radar"] or fecha_r < senales[sym]["fecha_radar"]):
                    senales[sym]["fecha_radar"] = fecha_r
                if precio_r > 0 and senales[sym]["precio_radar"] <= 0:
                    senales[sym]["precio_radar"] = precio_r
                if isinstance(sec, list) and len(sec) > len(senales[sym]["secuencia_colores"]):
                    senales[sym]["secuencia_colores"] = sec

    pre_ia = cargar_json_seguro(DATOS_PRE_EXPLOSION_FILE)
    _absorber(pre_ia.get("monedas", pre_ia))

    perlas = cargar_json_seguro(HISTORIAL_PERLAS_FILE)
    _absorber(perlas.get("graduadas_pre_explosion", {}), "🟢 VERDE")
    _absorber(perlas.get("posta", {}), "🟡 AMARILLO")

    hist_g = cargar_json_seguro(HISTORIAL_GANADORAS_FILE)
    _absorber(hist_g.get("registro_verdes", {}), "🟢 VERDE")

    return senales


def parse_fecha_ymd(s: str):
    if not s or len(s) < 10:
        return None
    try:
        return datetime.strptime(s[:10], "%Y-%m-%d").replace(tzinfo=TZ_ART)
    except Exception:
        return None


def auditar_cruce_y_reincidencia(hist: dict, mapa_mkt: dict, dt_hoy: datetime) -> dict:
    fecha_hoy_str = dt_hoy.strftime("%Y-%m-%d")
    mes_prefix = dt_hoy.strftime("%Y-%m")
    inicio_semana_dt = (dt_hoy - timedelta(days=dt_hoy.weekday())).replace(hour=0, minute=0, second=0, microsecond=0)

    dias_dict = hist.get("dias", {})
    dias_mes_auditados = sorted([d for d in dias_dict.keys() if d.startswith(mes_prefix)])
    if not dias_mes_auditados:
        dias_mes_auditados = sorted(dias_dict.keys())[-30:]

    # Mapear apariciones ganadoras por moneda en el mes y en todo el historial
    wins_por_moneda = {}
    for f_str, items in sorted(dias_dict.items()):
        if not isinstance(items, list):
            continue
        f_dt = parse_fecha_ymd(f_str)
        en_mes = f_str in dias_mes_auditados
        en_sem = (f_dt is not None and f_dt >= inicio_semana_dt)
        for it in items:
            if not isinstance(it, dict):
                continue
            sym = normalizar_symbol(it.get("symbol") or it.get("ticker"))
            if not sym or not es_cripto_spot_valida(sym):
                continue
            info = wins_por_moneda.setdefault(sym, {
                "symbol": sym,
                "ticker": ticker_base(sym),
                "veces_total": 0,
                "veces_mes": 0,
                "veces_sem": 0,
                "fechas_win": [],
                "base_inicial": safe_float(it.get("base_0"), 0.0),
                "min_precio": safe_float(it.get("base_0") or it.get("precio_actual"), 0.0),
                "max_precio": safe_float(it.get("precio_actual"), 0.0),
                "max_mes_pct": 0.0,
                "ultima_subida_pct": 0.0,
                "ultima_fecha": f_str,
                "ultimo_precio_win": safe_float(it.get("precio_actual"), 0.0)
            })
            p_b = safe_float(it.get("base_0"), 0.0)
            p_a = safe_float(it.get("precio_actual"), 0.0)
            sub = safe_float(it.get("subida_pct"), 0.0)

            info["veces_total"] += 1
            if en_mes:
                info["veces_mes"] += 1
                info["max_mes_pct"] = max(info["max_mes_pct"], sub)
            if en_sem:
                info["veces_sem"] += 1
            if f_str not in info["fechas_win"]:
                info["fechas_win"].append(f_str)
            if info["base_inicial"] <= 0 and p_b > 0:
                info["base_inicial"] = p_b
            precios_validos = [x for x in (p_b, p_a) if x > 0]
            if precios_validos:
                if info["min_precio"] <= 0:
                    info["min_precio"] = min(precios_validos)
                else:
                    info["min_precio"] = min(info["min_precio"], min(precios_validos))
                info["max_precio"] = max(info["max_precio"], max(precios_validos))
            if f_str >= info["ultima_fecha"]:
                info["ultima_fecha"] = f_str
                info["ultima_subida_pct"] = sub
                if p_a > 0:
                    info["ultimo_precio_win"] = p_a

    # 1. Auditoría Radar Pre-Explosión -> Ganadora (DETALLE_OPERACIONES y PARAMETROS_RADAR)
    senales_radar = cargar_senales_radar()
    detalle_ops = []
    demoras_aciertos = []
    subidas_dia_aciertos = []
    aciertos_bajo_precio_radar = 0
    aciertos_cnt = 0
    pendientes_cnt = 0
    expiradas_cnt = 0

    for sym, rad in senales_radar.items():
        f_rad_str = rad.get("fecha_radar") or fecha_hoy_str
        dt_rad = parse_fecha_ymd(f_rad_str) or dt_hoy
        p_rad = safe_float(rad.get("precio_radar"), 0.0)
        mkt = mapa_mkt.get(sym, {})
        p_vivo = safe_float(mkt.get("precio"), p_rad)

        win_info = wins_por_moneda.get(sym)
        fecha_win_match = None
        if win_info:
            for fw in sorted(win_info["fechas_win"]):
                if fw >= f_rad_str:
                    fecha_win_match = fw
                    break

        if fecha_win_match:
            dt_win = parse_fecha_ymd(fecha_win_match) or dt_hoy
            dias_demora = max(0, (dt_win - dt_rad).days)
            p_win = win_info["ultimo_precio_win"] if win_info["ultimo_precio_win"] > 0 else p_vivo
            sub_desde_rad = round(((p_win - p_rad) / p_rad) * 100.0, 2) if p_rad > 0 else 0.0
            sub_dia_win = round(win_info["ultima_subida_pct"], 2)

            aciertos_cnt += 1
            demoras_aciertos.append(dias_demora)
            if sub_dia_win > 0:
                subidas_dia_aciertos.append(sub_dia_win)
            if sub_desde_rad < 0:
                aciertos_bajo_precio_radar += 1

            detalle_ops.append({
                "moneda": ticker_base(sym),
                "symbol": sym,
                "categoria": rad["categoria"],
                "fecha_radar": f_rad_str,
                "precio_radar": p_rad,
                "estado": "ACIERTO",
                "fecha_ganadora": fecha_win_match,
                "precio_ganadora": p_win,
                "subida_desde_radar_pct": sub_desde_rad,
                "subida_dia_ganadora_pct": sub_dia_win,
                "dias_demora": dias_demora,
                "dias_espera": None
            })
        else:
            dias_espera = max(0, (dt_hoy - dt_rad).days)
            var_actual = round(((p_vivo - p_rad) / p_rad) * 100.0, 2) if p_rad > 0 and p_vivo > 0 else 0.0
            if dias_espera <= VENTANA_MADURACION_DIAS:
                estado_op = "PENDIENTE"
                pendientes_cnt += 1
            else:
                estado_op = "EXPIRADA (>10d)"
                expiradas_cnt += 1

            detalle_ops.append({
                "moneda": ticker_base(sym),
                "symbol": sym,
                "categoria": rad["categoria"],
                "fecha_radar": f_rad_str,
                "precio_radar": p_rad,
                "estado": estado_op,
                "fecha_ganadora": f"Esperando ({dias_espera}d)",
                "precio_ganadora": p_vivo,
                "subida_desde_radar_pct": var_actual,
                "subida_dia_ganadora_pct": 0.0,
                "dias_demora": None,
                "dias_espera": dias_espera
            })

    detalle_ops.sort(key=lambda x: (0 if x["estado"] == "ACIERTO" else (1 if x["estado"] == "PENDIENTE" else 2), x["fecha_ganadora"] if x["estado"] == "ACIERTO" else x["fecha_radar"]), reverse=False)

    total_universo = len(detalle_ops)
    cerradas = aciertos_cnt + expiradas_cnt
    efectividad_cerradas = round((aciertos_cnt / cerradas) * 100.0, 1) if cerradas > 0 else 0.0
    conversion_total = round((aciertos_cnt / total_universo) * 100.0, 1) if total_universo > 0 else 0.0
    prom_demora = round(statistics.mean(demoras_aciertos), 1) if demoras_aciertos else 0.0
    mediana_demora = round(statistics.median(demoras_aciertos), 1) if demoras_aciertos else 0.0
    prom_subida_win = round(statistics.mean(subidas_dia_aciertos), 1) if subidas_dia_aciertos else 0.0
    mediana_subida_win = round(statistics.median(subidas_dia_aciertos), 2) if subidas_dia_aciertos else 5.5
    pct_bajo_radar = round((aciertos_bajo_precio_radar / aciertos_cnt) * 100.0, 1) if aciertos_cnt > 0 else 0.0

    # 2. Tabla ASISTENTE_IA_GANADORAS (Reincidencia Mensual + Segunda Ola)
    filas_asistente = []
    for sym, w in wins_por_moneda.items():
        if w["veces_mes"] < 2 and w["veces_total"] < 2:
            continue
        mkt = mapa_mkt.get(sym, {})
        p_act = safe_float(mkt.get("precio"), w["ultimo_precio_win"])
        hoy_pct = safe_float(mkt.get("cambio_24h"), 0.0)
        p_max = max(w["max_precio"], p_act)
        p_min = min(w["min_precio"], p_act) if w["min_precio"] > 0 else p_act
        retroceso_pico_pct = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0
        pos_rango = round((p_act - p_min) / (p_max - p_min), 3) if (p_max - p_min) > 0 else 0.0

        # Clasificación táctica coherente con el reporte
        if retroceso_pico_pct <= -25.0 and pos_rango <= 0.15:
            estado_tac = "REINCIDENTE_RETROCESO_PROFUNDO"
            accion_sug = "VIGILAR_PISO_NO_APURAR"
            dictamen = f"Retroceso profundo ({retroceso_pico_pct:.1f}%) desde máximo mensual; vigilar piso y volumen antes de entrar."
            puntaje = min(35, 22 + w["veces_mes"])
        elif -25.0 < retroceso_pico_pct <= -10.0 and w["veces_mes"] >= 4:
            estado_tac = "SEGUNDA_OLA_SOPORTE"
            accion_sug = "PRIORIDAD_COMPRA_RETROCESO"
            dictamen = f"Ganadora reincidente ({w['veces_mes']}x mes) en retroceso sano ({retroceso_pico_pct:.1f}%); apta para entrada escalonada en soporte."
            puntaje = 35
        else:
            estado_tac = "REINCIDENTE_EN_DESCANSO"
            accion_sug = "VIGILAR_APOYO_SOPORTE"
            dictamen = f"Repite {w['veces_mes']} veces en el mes (máx +{w['max_mes_pct']:.2f}%); sumar bonus de seguimiento en soporte."
            puntaje = min(35, 28 + w["veces_mes"])

        filas_asistente.append({
            "moneda": w["ticker"],
            "symbol": sym,
            "veces_mes": w["veces_mes"],
            "veces_sem": w["veces_sem"],
            "max_mes_pct": round(w["max_mes_pct"], 2),
            "actual_usd": p_act,
            "hoy_pct": round(hoy_pct, 2),
            "retroceso_pico_pct": retroceso_pico_pct,
            "puntaje_matriz": puntaje,
            "estado_tactico": estado_tac,
            "accion_sugerida": accion_sug,
            "dictamen_ia": dictamen
        })

    filas_asistente.sort(key=lambda x: (x["veces_mes"], x["puntaje_matriz"], x["max_mes_pct"]), reverse=True)

    # 3. Tabla CRUCE_Y_PATRONES
    filas_cruce = []
    for sym, w in wins_por_moneda.items():
        mkt = mapa_mkt.get(sym, {})
        p_act = safe_float(mkt.get("precio"), w["ultimo_precio_win"])
        p_min = min(w["min_precio"], p_act) if w["min_precio"] > 0 else p_act
        p_max = max(w["max_precio"], p_act)
        pos_rango = round((p_act - p_min) / (p_max - p_min), 3) if (p_max - p_min) > 0 else 0.0

        if pos_rango >= 0.65:
            est_est = "⚠️ ZONA ALTA / CONSOLIDANDO"
        elif pos_rango <= 0.12 and safe_float(mkt.get("cambio_24h"), 0.0) < -3.0:
            est_est = "📉 EN RETROCESO"
        elif pos_rango <= 0.25:
            est_est = "🔄 LATERALIZANDO EN PISO"
        else:
            est_est = "📈 EN RECUPERACIÓN"

        rad = senales_radar.get(sym)
        en_radar = "✅ SÍ" if rad else "❌ NO"
        f_rad_1 = rad["fecha_radar"] if rad else "—"
        if rad and w["fechas_win"]:
            dt_r = parse_fecha_ymd(f_rad_1)
            dt_w1 = parse_fecha_ymd(sorted(w["fechas_win"])[0])
            if dt_r and dt_w1:
                diff_d = (dt_w1 - dt_r).days
                anticip = f"{diff_d}d antes" if diff_d > 0 else ("0d (Mismo día)" if diff_d == 0 else f"{abs(diff_d)}d después")
            else:
                anticip = "N/D"
        else:
            anticip = "Directa Spot"

        sec_col = " ➔ ".join(rad["secuencia_colores"][-12:]) if (rad and rad.get("secuencia_colores")) else "🟢 ➔ 🟡 ➔ 🟢"
        sec_col += f" (Últ: {w['ultima_fecha'][5:]})"
        prob_reb = min(92, max(42, int(52 + (w["veces_total"] * 4) + (12 if pos_rango <= 0.25 else 0))))

        filas_cruce.append({
            "moneda": w["ticker"],
            "symbol": sym,
            "veces_win": w["veces_total"],
            "primera_win": sorted(w["fechas_win"])[0],
            "ultima_win": sorted(w["fechas_win"])[-1],
            "base_usd": w["base_inicial"],
            "min_usd": p_min,
            "max_usd": p_max,
            "actual_usd": p_act,
            "pos_rango": pos_rango,
            "estado_estructura": est_est,
            "en_radar": en_radar,
            "primera_fecha_radar": f_rad_1,
            "anticipacion": anticip,
            "secuencia_colores": sec_col,
            "prob_rebote": f"{prob_reb}%"
        })

    filas_cruce.sort(key=lambda x: (x["veces_win"], x["ultima_win"]), reverse=True)

    lideres = ", ".join([x["moneda"] for x in filas_asistente[:6]]) or "Sin líderes aún"
    diag_global = (
        f"Diagnóstico Global IA ({dt_hoy.strftime('%Y-%m-%d %H:%M:%S ART')}): "
        f"Mes con {len(dias_mes_auditados)} días auditados. Líderes reincidentes detectados: {lideres}. "
        f"Conversión Radar->Ganadora: {aciertos_cnt} aciertos (demora aciertos: prom {prom_demora}d / mediana {mediana_demora}d)."
    )

    if GEMINI_API_KEY and filas_asistente:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            top_res = [
                {
                    "moneda": x["moneda"], "veces_mes": x["veces_mes"],
                    "retroceso_pico_pct": x["retroceso_pico_pct"], "estado": x["estado_tactico"]
                }
                for x in filas_asistente[:8]
            ]
            prompt = (
                "Eres el Analista IA de Monedas Ganadoras en Binance Spot. "
                "Resume en 1 oración ejecutiva en español el estado de reincidencia mensual y segunda ola:\n"
                f"Métricas: {aciertos_cnt}/{total_universo} aciertos Radar->Ganadora, demora mediana {mediana_demora}d.\n"
                f"Top reincidentes: {json.dumps(top_res, ensure_ascii=False)}"
            )
            for mod in MODELOS_GEMINI:
                try:
                    res = client.models.generate_content(model=mod, contents=prompt)
                    if res and res.text:
                        diag_global = f"Diagnóstico Global IA ({dt_hoy.strftime('%Y-%m-%d %H:%M:%S ART')}): {res.text.strip()[:260]}"
                        break
                except Exception:
                    continue
        except Exception:
            pass

    return {
        "diagnostico_global": diag_global,
        "dias_mes_auditados": len(dias_mes_auditados),
        "asistente_ia": filas_asistente,
        "cruce_patrones": filas_cruce[:200],
        "detalle_operaciones": detalle_ops,
        "parametros_radar": {
            "total_radar": total_universo,
            "aciertos": aciertos_cnt,
            "pendientes": pendientes_cnt,
            "expiradas": expiradas_cnt,
            "efectividad_cerradas_pct": efectividad_cerradas,
            "conversion_total_pct": conversion_total,
            "prom_demora_dias": prom_demora,
            "mediana_demora_dias": mediana_demora,
            "prom_subida_win_pct": prom_subida_win,
            "mediana_subida_win_pct": mediana_subida_win,
            "pct_aciertos_bajo_radar": pct_bajo_radar
        }
    }


# ==============================================================================
# PASO 3: EXPORTACIÓN DE JSONS PARA LA CADENA DE BOTS
# ==============================================================================
def exportar_jsons_cadena(auditoria: dict, dt_hoy: datetime):
    fecha_art = dt_hoy.strftime("%Y-%m-%d %H:%M:%S ART")
    pr = auditoria["parametros_radar"]

    # 1. reporte_ia_ganadoras.json (consumido por Gestor Semanal y Cerebro Central)
    monedas_map = {}
    for row in auditoria["asistente_ia"]:
        sym = row["symbol"]
        monedas_map[sym] = {
            "symbol": sym,
            "moneda": row["moneda"],
            "semaforo": "VERDE" if row["estado_tactico"] == "SEGUNDA_OLA_SOPORTE" else "AMARILLO",
            "estado": row["estado_tactico"],
            "accion_sugerida": row["accion_sugerida"],
            "veces_mes": row["veces_mes"],
            "veces_sem": row["veces_sem"],
            "max_mes_pct": row["max_mes_pct"],
            "retroceso_pico_pct": row["retroceso_pico_pct"],
            "puntaje_matriz": row["puntaje_matriz"],
            "diagnostico_ia": row["dictamen_ia"]
        }

    reporte_ia = {
        "actualizado_art": fecha_art,
        "diagnostico_global": auditoria["diagnostico_global"],
        "resumen_ia": auditoria["diagnostico_global"],
        "metricas_radar": pr,
        "monedas": monedas_map
    }
    guardar_json_seguro(REPORTE_IA_GANADORAS_FILE, reporte_ia)

    # 2. parametros_trading_auditoria.json (calibración real para Gestor Semanal)
    params_prev = cargar_json_seguro(PARAMETROS_AUDITORIA_FILE)
    params_prev["fecha_generacion_art"] = fecha_art
    params_prev["metricas_radar_ganadoras"] = {
        "total_senales_radar": pr["total_radar"],
        "aciertos_confirmados": pr["aciertos"],
        "en_seguimiento_activo": pr["pendientes"],
        "expiradas_10d": pr["expiradas"],
        "efectividad_cerradas_pct": pr["efectividad_cerradas_pct"],
        "conversion_total_pct": pr["conversion_total_pct"],
        "demora_aciertos_dias": {
            "promedio": pr["prom_demora_dias"],
            "mediana": pr["mediana_demora_dias"]
        },
        "rendimiento_aciertos": {
            "subida_dia_ganadora_promedio_pct": pr["prom_subida_win_pct"],
            "subida_dia_ganadora_mediana_pct": pr["mediana_subida_win_pct"],
            "pct_aciertos_bajo_precio_radar": pr["pct_aciertos_bajo_radar"]
        }
    }
    guardar_json_seguro(PARAMETROS_AUDITORIA_FILE, params_prev)


# ==============================================================================
# PASO 4: CONSTRUCCIÓN DEL EXCEL `AUDITORIA_VERDE_GANADORAS.xlsx` (5 HOJAS)
# ==============================================================================
def construir_excel_ganadoras(hist: dict, auditoria: dict, dt_hoy: datetime):
    wb = openpyxl.Workbook()

    fill_hdr = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    fill_sub = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    fill_verde = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    fill_amarillo = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_rojo = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    font_white = Font(color="FFFFFF", bold=True)
    font_title = Font(color="FFFFFF", bold=True, size=11)
    thin_side = Side(style="thin", color="CBD5E1")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # --------------------------------------------------------------------------
    # HOJA 1: CALENDARIO MENSUAL + RESUMEN SEMANAL (Ej. "NOVIEMBRE 2026")
    # --------------------------------------------------------------------------
    mes_nombre = MESES_ES.get(dt_hoy.month, "MES")
    ws_cal = wb.active
    ws_cal.title = f"{mes_nombre} {dt_hoy.year}"

    ws_cal.cell(1, 1, f"MONEDAS GANADORAS • {mes_nombre} {dt_hoy.year} (CIERRES DIARIOS: BASE 0% VS ACTUAL + RESUMEN SEMANAL)")
    ws_cal.cell(1, 1).fill = fill_hdr
    ws_cal.cell(1, 1).font = font_title

    # Armar bloques semanales (Lunes a Domingo + Resumen Semanal) del mes actual
    cal = calendar.Calendar(firstweekday=0)  # 0 = Lunes
    semanas_mes = cal.monthdatescalendar(dt_hoy.year, dt_hoy.month)
    dias_dict = hist.get("dias", {})

    fila_cursor = 3
    for semana in semanas_mes:
        # Encabezados de los 7 días (cols 1..41, salto de 6 cols por día) + Resumen Semanal (col 43)
        resumen_sem_items = {}
        for idx_d, fecha_d in enumerate(semana):
            col_ini = (idx_d * 6) + 1
            mes_d_nom = MESES_ES.get(fecha_d.month, "")
            dia_d_nom = DIAS_SEMANA_ES.get(fecha_d.weekday(), "")

            c_num = ws_cal.cell(fila_cursor, col_ini, fecha_d.day)
            c_tit = ws_cal.cell(fila_cursor, col_ini + 1, f"{mes_d_nom} - {dia_d_nom}")
            for cc in (c_num, c_tit):
                cc.fill = fill_sub
                cc.font = font_white

            sub_headers = ["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]
            for off, h_txt in enumerate(sub_headers):
                ch = ws_cal.cell(fila_cursor + 1, col_ini + off, h_txt)
                ch.fill = fill_hdr
                ch.font = font_white
                ch.alignment = Alignment(horizontal="center")

            f_key = fecha_d.strftime("%Y-%m-%d")
            registros_dia = dias_dict.get(f_key, [])
            for r_off, item in enumerate(registros_dia[:TOP_GANADORAS_DIA], start=2):
                r_dest = fila_cursor + r_off
                p_b = safe_float(item.get("base_0"), 0.0)
                p_a = safe_float(item.get("precio_actual"), 0.0)
                pct_dec = round(safe_float(item.get("subida_pct"), 0.0) / 100.0, 4)
                tkr = str(item.get("ticker") or ticker_base(item.get("symbol", "")))

                ws_cal.cell(r_dest, col_ini, item.get("rank", r_off - 1))
                ws_cal.cell(r_dest, col_ini + 1, tkr)
                ws_cal.cell(r_dest, col_ini + 2, p_b)
                ws_cal.cell(r_dest, col_ini + 3, p_a)
                c_pct = ws_cal.cell(r_dest, col_ini + 4, pct_dec)
                c_pct.number_format = "0.00%"
                c_pct.fill = fill_verde

                # Acumular mejor subida semanal para la columna RESUMEN SEMANAL
                if tkr not in resumen_sem_items or pct_dec > resumen_sem_items[tkr]["pct_dec"]:
                    resumen_sem_items[tkr] = {"ticker": tkr, "base_0": p_b, "actual": p_a, "pct_dec": pct_dec}

        # Bloque RESUMEN SEMANAL en columna 43
        col_res = 43
        c_rt = ws_cal.cell(fila_cursor, col_res, "RESUMEN SEMANAL")
        c_rt.fill = fill_sub
        c_rt.font = font_white
        for off, h_txt in enumerate(["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]):
            ch = ws_cal.cell(fila_cursor + 1, col_res + off, h_txt)
            ch.fill = fill_hdr
            ch.font = font_white
            ch.alignment = Alignment(horizontal="center")

        top_sem = sorted(resumen_sem_items.values(), key=lambda x: x["pct_dec"], reverse=True)[:TOP_GANADORAS_DIA]
        for idx_s, it_s in enumerate(top_sem, start=1):
            r_dest = fila_cursor + 1 + idx_s
            ws_cal.cell(r_dest, col_res, idx_s)
            ws_cal.cell(r_dest, col_res + 1, it_s["ticker"])
            ws_cal.cell(r_dest, col_res + 2, it_s["base_0"])
            ws_cal.cell(r_dest, col_res + 3, it_s["actual"])
            c_sp = ws_cal.cell(r_dest, col_res + 4, it_s["pct_dec"])
            c_sp.number_format = "0.00%"
            c_sp.fill = fill_verde

        fila_cursor += (TOP_GANADORAS_DIA + 4)

    # --------------------------------------------------------------------------
    # HOJA 2: ASISTENTE_IA_GANADORAS
    # --------------------------------------------------------------------------
    ws_ai = wb.create_sheet(title="ASISTENTE_IA_GANADORAS")
    ws_ai.cell(1, 1, "ASISTENTE IA • ETAPA MONEDAS GANADORAS (REINCIDENCIA MENSUAL + SEGUNDA OLA + REPORTE MATRIZ)").font = Font(bold=True, size=11)
    ws_ai.cell(2, 1, auditoria["diagnostico_global"]).font = Font(italic=True)

    headers_ai = [
        "MONEDA", "VECES MES", "VECES SEM", "MÁX MES %", "ACTUAL $", "HOY %",
        "RETROCESO PICO %", "PUNTAJE MATRIZ", "ESTADO TÁCTICO", "ACCIÓN SUGERIDA", "DICTAMEN ASISTENTE IA"
    ]
    for col_i, h in enumerate(headers_ai, start=1):
        c = ws_ai.cell(4, col_i, h)
        c.fill = fill_hdr
        c.font = font_white
        c.alignment = Alignment(horizontal="center")

    for r_i, row in enumerate(auditoria["asistente_ia"], start=5):
        ws_ai.cell(r_i, 1, row["moneda"])
        ws_ai.cell(r_i, 2, row["veces_mes"])
        ws_ai.cell(r_i, 3, row["veces_sem"])
        c_mm = ws_ai.cell(r_i, 4, round(row["max_mes_pct"] / 100.0, 4))
        c_mm.number_format = "0.00%"
        ws_ai.cell(r_i, 5, row["actual_usd"])
        c_hy = ws_ai.cell(r_i, 6, round(row["hoy_pct"] / 100.0, 4))
        c_hy.number_format = "0.00%"
        c_rp = ws_ai.cell(r_i, 7, round(row["retroceso_pico_pct"] / 100.0, 4))
        c_rp.number_format = "0.00%"
        ws_ai.cell(r_i, 8, row["puntaje_matriz"])
        c_est = ws_ai.cell(r_i, 9, row["estado_tactico"])
        ws_ai.cell(r_i, 10, row["accion_sugerida"])
        ws_ai.cell(r_i, 11, row["dictamen_ia"])

        if row["estado_tactico"] == "SEGUNDA_OLA_SOPORTE":
            c_est.fill = fill_verde
        elif row["estado_tactico"] == "REINCIDENTE_EN_DESCANSO":
            c_est.fill = fill_amarillo
        else:
            c_est.fill = fill_rojo

    # --------------------------------------------------------------------------
    # HOJA 3: PARAMETROS_RADAR
    # --------------------------------------------------------------------------
    ws_pr = wb.create_sheet(title="PARAMETROS_RADAR")
    ws_pr.cell(1, 1, "AUDITORÍA REALIDAD: RADAR PRE-EXPLOSIÓN -> MONEDA GANADORA").font = Font(bold=True, size=11)
    ws_pr.cell(2, 1, f"Actualizado: {dt_hoy.strftime('%Y-%m-%d %H:%M ART')}").font = Font(italic=True)

    for col_i, h in enumerate(["Parámetro Evaluado", "Valor Real", "Interpretación Táctica"], start=1):
        c = ws_pr.cell(4, col_i, h)
        c.fill = fill_hdr
        c.font = font_white
        c.alignment = Alignment(horizontal="center")

    pr = auditoria["parametros_radar"]
    filas_pr = [
        ("Total Monedas Detectadas en Radar", pr["total_radar"], "Universo auditado desde Pre-Explosión"),
        ("Aciertos Confirmados (Llegaron a Ganadoras)", pr["aciertos"], "Monedas que entraron al Top Ganadoras"),
        ("En Seguimiento Activo (<= 10 días)", pr["pendientes"], "Aún dentro de la ventana de maduración"),
        ("Expiradas (> 10 días sin ganar)", pr["expiradas"], "Señales cerradas fuera de ventana de 10d"),
        ("Efectividad sobre Señales Cerradas", f"{pr['efectividad_cerradas_pct']}%", "Aciertos / (Aciertos + Expiradas >10d)"),
        ("Conversión Real sobre Universo Total", f"{pr['conversion_total_pct']}%", "Aciertos / Total Monedas Auditadas"),
        ("TIEMPO PROMEDIO DE DEMORA (Aciertos)", f"{pr['prom_demora_dias']} días", "Calculado exclusivamente sobre ACIERTO confirmados"),
        ("MEDIANA DE DEMORA (Aciertos)", f"{pr['mediana_demora_dias']} días", "Tiempo típico hasta el pump en ACIERTO confirmados"),
        ("Subida Promedio al Convertirse en Ganadora", f"+{pr['prom_subida_win_pct']}%", "Rendimiento promedio en el día de explosión")
    ]
    for r_i, (p_nom, p_val, p_int) in enumerate(filas_pr, start=5):
        ws_pr.cell(r_i, 1, p_nom)
        ws_pr.cell(r_i, 2, p_val)
        ws_pr.cell(r_i, 3, p_int)

    # --------------------------------------------------------------------------
    # HOJA 4: DETALLE_OPERACIONES
    # --------------------------------------------------------------------------
    ws_det = wb.create_sheet(title="DETALLE_OPERACIONES")
    headers_det = [
        "MONEDA", "CATEGORÍA", "FECHA RADAR", "PRECIO RADAR", "ESTADO",
        "FECHA GANADORA", "PRECIO GANADORA", "SUBIDA DESDE RADAR %",
        "SUBIDA DÍA GANADORA %", "DÍAS DEMORA (ACIERTO)", "DÍAS ESPERA (PEND/EXP)"
    ]
    for col_i, h in enumerate(headers_det, start=1):
        c = ws_det.cell(1, col_i, h)
        c.fill = fill_hdr
        c.font = font_white
        c.alignment = Alignment(horizontal="center")

    for r_i, op in enumerate(auditoria["detalle_operaciones"], start=2):
        ws_det.cell(r_i, 1, op["moneda"])
        ws_det.cell(r_i, 2, op["categoria"])
        ws_det.cell(r_i, 3, op["fecha_radar"])
        ws_det.cell(r_i, 4, op["precio_radar"])
        c_est = ws_det.cell(r_i, 5, op["estado"])
        ws_det.cell(r_i, 6, op["fecha_ganadora"])
        ws_det.cell(r_i, 7, op["precio_ganadora"])
        ws_det.cell(r_i, 8, op["subida_desde_radar_pct"])
        ws_det.cell(r_i, 9, op["subida_dia_ganadora_pct"])
        ws_det.cell(r_i, 10, op["dias_demora"])
        ws_det.cell(r_i, 11, op["dias_espera"])

        if op["estado"] == "ACIERTO":
            c_est.fill = fill_verde
        elif op["estado"] == "PENDIENTE":
            c_est.fill = fill_amarillo
        else:
            c_est.fill = fill_rojo

    # --------------------------------------------------------------------------
    # HOJA 5: CRUCE_Y_PATRONES
    # --------------------------------------------------------------------------
    ws_cr = wb.create_sheet(title="CRUCE_Y_PATRONES")
    ws_cr.cell(1, 1, "CRUCE GANADORAS VS PRE-EXPLOSIÓN • PRECIOS BASE/MÍN/MÁX, LATERALIZACIÓN Y ANTICIPACIÓN").font = Font(bold=True, size=11)

    headers_cr = [
        "MONEDA", "VECES WIN", "1ª WIN", "ÚLT. WIN", "$ BASE", "$ MÍNIMO",
        "$ MÁXIMO", "$ ACTUAL", "POS. RANGO", "ESTADO ESTRUCTURA",
        "EN RADAR PRE-EXP", "1ª FECHA RADAR", "ANTICIPACIÓN", "SECUENCIA COLORES", "PROB. REBOTE"
    ]
    for col_i, h in enumerate(headers_cr, start=1):
        c = ws_cr.cell(3, col_i, h)
        c.fill = fill_hdr
        c.font = font_white
        c.alignment = Alignment(horizontal="center")

    for r_i, cr in enumerate(auditoria["cruce_patrones"], start=4):
        ws_cr.cell(r_i, 1, cr["moneda"])
        ws_cr.cell(r_i, 2, cr["veces_win"])
        ws_cr.cell(r_i, 3, cr["primera_win"])
        ws_cr.cell(r_i, 4, cr["ultima_win"])
        ws_cr.cell(r_i, 5, cr["base_usd"])
        ws_cr.cell(r_i, 6, cr["min_usd"])
        ws_cr.cell(r_i, 7, cr["max_usd"])
        ws_cr.cell(r_i, 8, cr["actual_usd"])
        ws_cr.cell(r_i, 9, cr["pos_rango"])
        ws_cr.cell(r_i, 10, cr["estado_estructura"])
        ws_cr.cell(r_i, 11, cr["en_radar"])
        ws_cr.cell(r_i, 12, cr["primera_fecha_radar"])
        ws_cr.cell(r_i, 13, cr["anticipacion"])
        ws_cr.cell(r_i, 14, cr["secuencia_colores"])
        ws_cr.cell(r_i, 15, cr["prob_rebote"])

    for sheet in (ws_ai, ws_pr, ws_det, ws_cr):
        for col in sheet.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            sheet.column_dimensions[col[0].column_letter].width = min(max_len + 4, 48)

    wb.save(EXCEL_GANADORAS_FILE)


# ==============================================================================
# PASO 5: NOTIFICACIÓN TELEGRAM (MENSAJE + EXCEL)
# ==============================================================================
def enviar_telegram_texto(texto: str) -> bool:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return False
    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto.strip(),
        "parse_mode": "HTML",
        "disable_web_page_preview": True
    }
    if TELEGRAM_TOPIC_ID.isdigit():
        payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        r = requests.post(url, json=payload, timeout=15).json()
        if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
            payload.pop("message_thread_id", None)
            r = requests.post(url, json=payload, timeout=15).json()
        return bool(r.get("ok"))
    except Exception as e:
        print(f"⚠️ Error Telegram texto Ganadoras: {e}")
        return False


def enviar_excel_telegram(caption: str) -> bool:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(EXCEL_GANADORAS_FILE):
        return False
    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendDocument"
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000], "parse_mode": "HTML"}
    if TELEGRAM_TOPIC_ID.isdigit():
        data["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        with open(EXCEL_GANADORAS_FILE, "rb") as f:
            r = requests.post(url, data=data, files={"document": f}, timeout=25).json()
            if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
                data.pop("message_thread_id", None)
                f.seek(0)
                r = requests.post(url, data=data, files={"document": f}, timeout=25).json()
        return bool(r.get("ok"))
    except Exception as e:
        print(f"⚠️ Error Telegram Excel Ganadoras: {e}")
        return False


def construir_mensaje_telegram(top_hoy: list, auditoria: dict, dt_hoy: datetime) -> str:
    ahora_str = dt_hoy.strftime("%Y-%m-%d %H:%M ART")
    pr = auditoria["parametros_radar"]
    seg_ola = [x for x in auditoria["asistente_ia"] if x["estado_tactico"] == "SEGUNDA_OLA_SOPORTE"][:5]

    lineas = [
        "🏆 <b>MONEDAS GANADORAS • AUDITORÍA DIARIA Y REINCIDENCIA</b>",
        f"📅 <code>{ahora_str}</code>",
        "",
        f"📊 <b>Efectividad Radar ➔ Ganadora:</b> <b>{pr['efectividad_cerradas_pct']}%</b> "
        f"(<code>{pr['aciertos']}</code> aciertos / <code>{pr['total_radar']}</code> radar | Mediana: <code>{pr['mediana_demora_dias']}d</code>)",
        "",
        "🔥 <b>TOP GANADORAS HOY (BINANCE SPOT):</b>"
    ]
    for it in top_hoy[:10]:
        lineas.append(
            f"<b>{it['rank']}. {html.escape(it['ticker'])}</b>: <b>+{safe_float(it['subida_pct']):.2f}%</b> "
            f"(<code>{formatear_precio(it['base_0'])}</code> ➔ <code>{formatear_precio(it['precio_actual'])}</code>)"
        )

    if seg_ola:
        lineas.append("")
        lineas.append("🎯 <b>REINCIDENTES EN SEGUNDA OLA (SOPORTE):</b>")
        for s in seg_ola:
            lineas.append(
                f"• <b>{html.escape(s['moneda'])}</b> ({s['veces_mes']}x mes | Pico: <code>{s['retroceso_pico_pct']:+.1f}%</code>): "
                f"<i>{html.escape(s['accion_sugerida'])}</i>"
            )

    lineas.append("")
    lineas.append(f"🧠 <i>{html.escape(auditoria['diagnostico_global'])}</i>")
    return "\n".join(lineas).strip()


# ==============================================================================
# ORQUESTADOR PRINCIPAL
# ==============================================================================
def ejecutar_bot_ganadoras():
    t0 = time.time()
    dt_hoy = ahora_art()
    print(f"🏆 INICIANDO BOT MONEDAS GANADORAS ({dt_hoy.strftime('%Y-%m-%d %H:%M:%S ART')})...")

    s = crear_sesion_binance()
    mapa_mkt = obtener_mercado_binance(s)
    if not mapa_mkt:
        print("❌ Sin respuesta de Binance Spot.")
        return

    hist = cargar_historial_ganadoras()
    top_hoy = actualizar_ganadoras_del_dia(s, mapa_mkt, hist, dt_hoy)
    guardar_json_seguro(HISTORIAL_GANADORAS_FILE, hist)

    auditoria = auditar_cruce_y_reincidencia(hist, mapa_mkt, dt_hoy)
    exportar_jsons_cadena(auditoria, dt_hoy)
    construir_excel_ganadoras(hist, auditoria, dt_hoy)

    msg = construir_mensaje_telegram(top_hoy, auditoria, dt_hoy)
    ok_msg = enviar_telegram_texto(msg)
    time.sleep(1.0)
    caption_xls = (
        f"📎 <b>AUDITORÍA MONEDAS GANADORAS ({dt_hoy.strftime('%d/%m/%Y %H:%M ART')})</b>\n"
        "📊 5 Pestañas: Calendario Mensual, Asistente IA Reincidencia, Parámetros Radar, Detalle Operaciones y Cruce Pre-Explosión."
    )
    ok_xls = enviar_excel_telegram(caption_xls)

    print(
        f"✅ Finalizado en {round(time.time() - t0, 2)}s | "
        f"Ganadoras hoy: {len(top_hoy)} | Aciertos Radar: {auditoria['parametros_radar']['aciertos']} | "
        f"Telegram Msg: {ok_msg} | Excel: {ok_xls}"
    )


if __name__ == "__main__":
    ejecutar_bot_ganadoras()
