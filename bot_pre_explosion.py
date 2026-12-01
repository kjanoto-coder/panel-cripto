import os
import sys
import json
import html
import glob
import logging
import subprocess
from datetime import datetime, date, timezone, timedelta

# ==============================================================================
# AUTO-INSTALACIÓN SEGURA DE DEPENDENCIAS
# ==============================================================================
for mod, pkg in [
    ("requests", "requests"),
    ("pandas", "pandas"),
    ("numpy", "numpy"),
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
import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    from google import genai
except Exception:
    genai = None

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("bot_pre_explosion")

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL Y VARIABLES DE ENTORNO
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (
    os.getenv("TOPIC_ID_PRE_EXPLOSION")
    or os.getenv("TELEGRAM_MESSAGE_THREAD_ID")
    or os.getenv("TOPIC_ID_CENTRAL")
    or "1"
).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()

HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
HISTORIAL_PERLAS_FILE = "historial_perlas.json"
REPORTE_IA_PRE_FILE = "reporte_ia_pre_explosion.json"
EXCEL_PRE_FILE = "AUDITORIA_PRE_EXPLOSION.xlsx"

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]

UMBRAL_GANADORA_PCT = 8.0
UMBRAL_STOP_INVALIDACION_PCT = -7.0
VENTANA_MADURACION_DIAS = 20

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "BUSD", "AEUR", "EURI",
    "USD1", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "PAXG", "XAUT", "U", "USDG",
    "USDS", "PYUSD", "GUSD", "SUSD", "FRAX", "CREAM", "EPX", "FOR", "VGX", "WNXM",
    "BOND", "LOOM", "OAX", "MULTI", "KP3R", "AKRO", "BLZ", "WRX", "SNXXB", "MSTRB",
    "GBP", "TRY", "BRL", "ARS",
}

_CACHE_TECNICO = {}

# ==============================================================================
# 2. UTILIDADES DE FECHA Y FORMATO
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(TZ_ART)

def _extraer_dt_art(ctx_o_dt) -> datetime:
    if isinstance(ctx_o_dt, dict):
        dt = ctx_o_dt.get("dt_art")
        return dt if isinstance(dt, datetime) else ahora_art()
    if isinstance(ctx_o_dt, datetime):
        return ctx_o_dt
    return ahora_art()

def _parsear_fecha(val) -> date:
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

def formatear_precio(p) -> str:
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
# 3. CONEXIÓN A BINANCE Y ANÁLISIS TÉCNICO
# ==============================================================================
def crear_sesion_binance() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json",
        "Cache-Control": "no-cache",
    })
    return s

def obtener_datos_binance(session: requests.Session):
    _CACHE_TECNICO.clear()
    spot_activos, tickers_spot, vol_futuros = set(), [], {}
    for url in [
        "https://api.binance.com/api/v3/exchangeInfo",
        "https://data-api.binance.vision/api/v3/exchangeInfo",
    ]:
        try:
            res = session.get(url, timeout=12)
            if res.status_code == 200:
                spot_activos = {
                    s["symbol"]
                    for s in res.json().get("symbols", [])
                    if s.get("status") == "TRADING" and s.get("quoteAsset") == "USDT"
                }
                if spot_activos:
                    break
        except Exception:
            continue
    for url in [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr",
    ]:
        try:
            r = session.get(url, timeout=15)
            if r.status_code == 200 and isinstance(r.json(), list) and r.json():
                tickers_spot = r.json()
                break
        except Exception:
            continue
    try:
        rf = session.get("https://fapi.binance.com/fapi/v1/ticker/24hr", timeout=10)
        if rf.status_code == 200 and isinstance(rf.json(), list):
            for item in rf.json():
                sym = item.get("symbol", "")
                if sym.endswith("USDT"):
                    vol_futuros[sym] = float(item.get("quoteVolume", 0))
    except Exception:
        pass
    return spot_activos, tickers_spot, vol_futuros

def calcular_rsi(cierres: list, p: int = 14) -> float:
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

def analizar_tecnico_pre_explosion(session: requests.Session, symbol: str) -> dict:
    if symbol in _CACHE_TECNICO:
        return dict(_CACHE_TECNICO[symbol])
    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r1d = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1d", "limit": 90}, timeout=7)
            r1h = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1h", "limit": 25}, timeout=7)
            r15 = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "15m", "limit": 12}, timeout=7)
            if r1d.status_code == 200 and r1h.status_code == 200 and r15.status_code == 200:
                k1d, k1h, k15 = r1d.json(), r1h.json(), r15.json()
                if len(k1d) < 15 or len(k1h) < 15:
                    continue
                c1d = [float(x[4]) for x in k1d]
                l1d = [float(x[3]) for x in k1d]
                h1d = [float(x[2]) for x in k1d]
                p_act = c1d[-1]
                lo, hi = min(l1d), max(h1d)
                pos_rango = round(((p_act - lo) / (hi - lo)) * 100, 1) if (hi - lo) > 0 else 50.0
                caida_3d = round(((c1d[-1] - c1d[-4]) / c1d[-4]) * 100, 2) if len(c1d) >= 4 and c1d[-4] > 0 else 0.0
                c1h = [float(x[4]) for x in k1h]
                o1h, cl1h = float(k1h[-1][1]), c1h[-1]
                o15, cl15 = float(k15[-1][1]), float(k15[-1][4])
                var_1h = round(((cl1h - o1h) / o1h) * 100, 2) if o1h > 0 else 0.0
                var_15m = round(((cl15 - o15) / o15) * 100, 2) if o15 > 0 else 0.0
                rsi_1h = calcular_rsi(c1h, 14)
                v_rec = sum(float(x[7]) for x in k1h[-2:]) / 2.0
                v_prev = sum(float(x[7]) for x in k1h[-12:-2]) / 10.0 if len(k1h) >= 12 else v_rec
                vol_surge = round(v_rec / v_prev, 2) if v_prev > 0 else 1.0
                if caida_3d <= -12.0:
                    est_1d = "Caída Libre 1d"
                elif pos_rango <= 35:
                    est_1d = "Suelo / Base 1d"
                elif pos_rango <= 65:
                    est_1d = "Recuperación 1d"
                else:
                    est_1d = "Tramo Alto 1d"
                score = 35
                if vol_surge >= 1.6:
                    score += 22
                elif vol_surge >= 1.2:
                    score += 14
                if 45.0 <= rsi_1h <= 68.0:
                    score += 15
                if var_1h > 0 and var_15m >= 0:
                    score += 12
                if est_1d in ("Suelo / Base 1d", "Recuperación 1d"):
                    score += 10
                if est_1d == "Caída Libre 1d":
                    score -= 30
                out = {
                    "ok": True,
                    "score_tecnico": max(10, min(98, score)),
                    "var_1h": var_1h,
                    "var_15m": var_15m,
                    "rsi_1h": rsi_1h,
                    "vol_surge": vol_surge,
                    "pos_rango_1d": pos_rango,
                    "estructura_1d": est_1d,
                }
                _CACHE_TECNICO[symbol] = out
                return dict(out)
        except Exception:
            continue
    return {"ok": False, "score_tecnico": 0}

# ==============================================================================
# 4. LECTURA DE HISTORIAL PREVIO (EXCEL ANTERIOR + JSON)
# ==============================================================================
def _leer_hoja_con_encabezado(path: str, sheet: str) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    hdr_idx = None
    for idx in range(min(10, len(raw))):
        vals = [str(v).strip() for v in raw.iloc[idx] if pd.notna(v)]
        if any(v.upper() in ("MONEDA", "TICKER", "BLOQUE", "SETUP") for v in vals):
            hdr_idx = idx
            break
    if hdr_idx is None:
        return pd.read_excel(path, sheet_name=sheet)
    cols = [
        str(v).strip() if pd.notna(v) and str(v).strip() != "" else f"Col_{i}"
        for i, v in enumerate(raw.iloc[hdr_idx])
    ]
    df = raw.iloc[hdr_idx + 1:].copy()
    df.columns = cols
    return df.dropna(how="all").reset_index(drop=True)

def cargar_historial_excel_previo(excluir_archivo: str = EXCEL_PRE_FILE) -> dict:
    """Busca el archivo Excel previo más reciente de Pre-Explosión para no perder historial."""
    candidatos = [
        p for p in glob.glob("AUDITORIA_PRE_EXPLOSION*.xlsx")
        if os.path.abspath(p) != os.path.abspath(excluir_archivo)
    ]
    if not candidatos and os.path.exists(excluir_archivo):
        candidatos = [excluir_archivo]
    candidatos.sort(key=lambda p: os.path.getmtime(p), reverse=True)

    resultado = {
        "archivo_fuente": "",
        "trazabilidad_339": pd.DataFrame(),
        "registro_maestro": pd.DataFrame(),
        "freq_por_moneda": {},
    }
    for ruta in candidatos:
        try:
            xls = pd.ExcelFile(ruta)
            hojas = xls.sheet_names
            df_traz = pd.DataFrame()
            df_reg = pd.DataFrame()

            if "6_TRAZABILIDAD_Y_PATRONES" in hojas:
                df_traz = _leer_hoja_con_encabezado(ruta, "6_TRAZABILIDAD_Y_PATRONES")
            elif "3_CATALOGO_339_MONEDAS" in hojas:
                df_traz = _leer_hoja_con_encabezado(ruta, "3_CATALOGO_339_MONEDAS")

            if "4_RANKING_MONEDAS" in hojas:
                df_rk = _leer_hoja_con_encabezado(ruta, "4_RANKING_MONEDAS")
                if not df_traz.empty and not df_rk.empty and "Moneda" in df_traz.columns and "Moneda" in df_rk.columns:
                    df_traz = df_traz.merge(
                        df_rk.drop(columns=["N°"], errors="ignore"),
                        on="Moneda",
                        how="left",
                        suffixes=("", "_rk"),
                    )

            if "3_REGISTRO_MAESTRO" in hojas:
                df_reg = _leer_hoja_con_encabezado(ruta, "3_REGISTRO_MAESTRO")
            elif "4_REGISTRO_MAESTRO" in hojas:
                df_reg = _leer_hoja_con_encabezado(ruta, "4_REGISTRO_MAESTRO")

            freq_map = {}
            if not df_reg.empty and "Moneda" in df_reg.columns and "Fecha" in df_reg.columns:
                tmp = df_reg.copy()
                tmp["sym"] = tmp["Moneda"].astype(str).str.strip().str.upper()
                tmp["dt"] = pd.to_datetime(tmp["Fecha"], errors="coerce")
                tmp["mes"] = tmp["dt"].dt.to_period("M").astype(str)
                tmp["semana_iso"] = tmp["dt"].dt.strftime("%Y-W%V")
                for sym, grp in tmp.groupby("sym"):
                    if not sym or sym == "NAN":
                        continue
                    freq_map[sym] = {
                        "senales_hist": int(len(grp)),
                        "dias_unicos_hist": int(grp["Fecha"].nunique()),
                        "semanas_activas_hist": int(grp["semana_iso"].nunique()),
                        "oct_senales": int((grp["mes"] == "2026-10").sum()),
                        "nov_senales": int((grp["mes"] == "2026-11").sum()),
                        "primera_fecha_hist": str(grp["Fecha"].min())[:10],
                        "ultima_fecha_hist": str(grp["Fecha"].max())[:10],
                    }

            resultado["archivo_fuente"] = ruta
            resultado["trazabilidad_339"] = df_traz
            resultado["registro_maestro"] = df_reg
            resultado["freq_por_moneda"] = freq_map
            log.info(f"Historial Excel cargado desde '{ruta}' (traz={len(df_traz)}, maestro={len(df_reg)}).")
            break
        except Exception as e:
            log.warning(f"No se pudo leer historial previo de '{ruta}': {e}")
    return resultado

# ==============================================================================
# 5. PASOS DEL PIPELINE EN CADENA
# ==============================================================================
def paso_1_hidratar_registro(ctx: dict) -> dict:
    dt_art = _extraer_dt_art(ctx)
    ctx["dt_art"] = dt_art
    fecha_hoy = dt_art.strftime("%Y-%m-%d")
    ts_now = dt_art.strftime("%Y-%m-%d %H:%M")
    log.info(f"[PASO 1/6] Hidratando registro e historial Pre-Explosión ({fecha_hoy})...")

    data = {
        "ultima_actualizacion": ts_now,
        "dias": {},
        "ultimo_reporte_semanal": "",
        "registro_verdes": {},
    }
    if os.path.exists(HISTORIAL_GANADORAS_FILE):
        try:
            with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                data.update(loaded)
                if not isinstance(data.get("dias"), dict):
                    data["dias"] = {}
                if not isinstance(data.get("registro_verdes"), dict):
                    data["registro_verdes"] = {}
        except Exception as e:
            log.warning(f"Error leyendo {HISTORIAL_GANADORAS_FILE}: {e}")

    if os.path.exists(HISTORIAL_PERLAS_FILE):
        try:
            with open(HISTORIAL_PERLAS_FILE, "r", encoding="utf-8") as f:
                dp = json.load(f)
            grad = dp.get("graduadas_pre_explosion") if isinstance(dp, dict) else {}
            if isinstance(grad, dict):
                reg = data["registro_verdes"]
                for sym, info in grad.items():
                    if sym not in reg:
                        base = str(info.get("base") or sym.replace("USDT", "")).upper()
                        reg[sym] = {
                            "symbol": sym,
                            "ticker": base,
                            "fecha_verde": str(info.get("fecha_iso") or fecha_hoy)[:10],
                            "ts_verde": ts_now,
                            "precio_verde": float(info.get("precio_ref") or 0.0),
                            "es_oro": bool(info.get("estrellas", 0) >= 3),
                            "origen": str(info.get("origen") or "CAZADOR_TACTICO"),
                            "estado": "PENDIENTE",
                            "cumple_ley1": bool(info.get("cumple_ley1", True)),
                            "recurrencia_cazador": int(info.get("recurrencia_cazador", 1)),
                            "ventana_tiempo_est": str(info.get("ventana_tiempo_est") or "2-4 días"),
                            "dias_subida_est": float(info.get("dias_subida_est") or 3.0),
                            "score_ley6": float(info.get("score_ley6", 65.0)),
                            "conv_historica_pct": float(info.get("prob_conv_est", 65.5)),
                            "motivo_pase_etapa1": "Sincronizada desde Cazador Táctico",
                            "fecha_ganadora": "",
                            "precio_ganadora": 0.0,
                            "subida_real_pct": 0.0,
                            "subida_24h_dia_pct": 0.0,
                            "dias_demora": None,
                        }
        except Exception as e:
            log.warning(f"Error sincronizando {HISTORIAL_PERLAS_FILE}: {e}")

    hist_excel = cargar_historial_excel_previo(EXCEL_PRE_FILE)
    ctx["hist_excel"] = hist_excel
    data["ultima_actualizacion"] = ts_now
    ctx["data_ganadoras"] = data
    ctx["fecha_hoy"] = fecha_hoy
    ctx["ts_now"] = ts_now
    return ctx

def paso_2_obtener_mercado(ctx: dict) -> dict:
    log.info("[PASO 2/6] Consultando mercado en Binance...")
    session = crear_sesion_binance()
    activos, tickers, vol_fut = obtener_datos_binance(session)
    ctx["session"] = session
    ctx["activos"] = activos
    ctx["vol_fut"] = vol_fut
    mapa_mkt = {}
    web_spot = []
    for t in tickers:
        sym = t.get("symbol", "")
        if not sym.endswith("USDT") or sym not in activos:
            continue
        base = sym[:-4]
        if base in EXCL_BASE or any(x in base for x in ["UP", "DOWN", "BULL", "BEAR"]):
            continue
        try:
            lp = float(t["lastPrice"])
            pct = float(t["priceChangePercent"])
            vq = float(t["quoteVolume"])
            hp = float(t["highPrice"])
            lowp = float(t["lowPrice"])
            if lp <= 0:
                continue
            rango = hp - lowp
            pos_rango = ((lp - lowp) / rango) if rango > 0 else 0.5
            item = {
                "symbol": sym,
                "base": base,
                "precio_f": lp,
                "pct_24h": pct,
                "vol_spot": vq,
                "vol_total": vq + vol_fut.get(sym, 0.0),
                "high_f": hp,
                "low_f": lowp,
                "pos_rango_24h": pos_rango,
            }
            mapa_mkt[sym] = item
            if item["vol_total"] >= 200_000:
                web_spot.append(item)
        except Exception:
            continue
    ctx["mapa_mkt"] = mapa_mkt
    ctx["web_spot"] = web_spot
    ctx["mercado_ok"] = bool(mapa_mkt)
    return ctx

def _catalogar_fila(r: dict) -> str:
    tags = []
    app = float(r.get("apariciones_total") or 0)
    gan = float(r.get("ganadoras_hist") or 0)
    prob_reb = float(r.get("prob_rebote_pct") or 0.5)
    pos_r = float(r.get("pos_rango_pct") if r.get("pos_rango_pct") is not None else 0.5)
    esc = str(r.get("escalo_color") or "")
    est = str(r.get("estructura_actual") or "")
    if app >= 20 and ("SÍ" in esc.upper() or prob_reb >= 0.75):
        tags.append("MONEDA_RESORTE")
    elif app >= 10:
        tags.append("REINCIDENTE")
    if gan >= 5:
        tags.append("GANADORA_FRECUENTE")
    if (pos_r <= 0.35) or ("PISO" in est.upper()) or ("BASE" in est.upper()):
        tags.append("EN_BASE_PISO")
    return " | ".join(tags) if tags else "OBSERVACION"

def paso_3_evaluar_verdes_y_perdedoras(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 3/6] Evaluando evolución, catálogo histórico y bloques Verde/Amarillo/Rojo...")
    data = ctx["data_ganadoras"]
    reg = data.setdefault("registro_verdes", {})
    mapa_mkt = ctx["mapa_mkt"]
    web_spot = ctx["web_spot"]
    fecha_hoy = ctx["fecha_hoy"]
    hoy_dt = _extraer_dt_art(ctx).date()

    perdedoras = sorted([x for x in web_spot if x["pct_24h"] < 0], key=lambda k: k["pct_24h"])[:10]
    mapa_perdedoras = {}
    for p in perdedoras:
        if p["pct_24h"] <= -10.0 or p["pos_rango_24h"] <= 0.12:
            p["estado_perd"] = "CAÍDA LIBRE"
        elif p["pos_rango_24h"] <= 0.30:
            p["estado_perd"] = "ZONA DE PISO / REBOTE"
        else:
            p["estado_perd"] = "RETROCESO CONTENIDO"
        mapa_perdedoras[p["symbol"]] = p

    ganadoras_24h = sorted([x for x in web_spot if x["pct_24h"] >= UMBRAL_GANADORA_PCT], key=lambda k: k["pct_24h"], reverse=True)[:10]
    alertas_disparo = []
    activas_ranking = []

    hist_excel = ctx.get("hist_excel", {})
    df_traz = hist_excel.get("trazabilidad_339", pd.DataFrame())
    freq_map = hist_excel.get("freq_por_moneda", {})

    # Construir diccionario de trazabilidad histórica por ticker
    traz_lookup = {}
    if not df_traz.empty and "Moneda" in df_traz.columns:
        for _, row in df_traz.iterrows():
            tk = str(row.get("Moneda") or "").strip().upper()
            if not tk or tk == "NAN":
                continue
            traz_lookup[tk] = {
                "apariciones": pd.to_numeric(row.get("Apariciones"), errors="coerce"),
                "dias_radar": pd.to_numeric(row.get("Días Radar"), errors="coerce"),
                "primera_fecha": str(row.get("1ª Fecha") or "")[:10],
                "ultima_fecha": str(row.get("Última Fecha") or "")[:10],
                "color_ini": str(row.get("Color Ini") or ""),
                "secuencia_colores": str(row.get("Secuencia Colores") or ""),
                "color_actual": str(row.get("Color Actual") or ""),
                "escalo_color": str(row.get("Escaló Color") or ""),
                "base_radar": pd.to_numeric(row.get("$ Base Radar"), errors="coerce"),
                "minimo_hist": pd.to_numeric(row.get("$ Mínimo"), errors="coerce"),
                "maximo_hist": pd.to_numeric(row.get("$ Máximo"), errors="coerce"),
                "lateraliz_hist": pd.to_numeric(row.get("$ Lateraliz."), errors="coerce"),
                "subida_max_hist": pd.to_numeric(row.get("Subida Máx %"), errors="coerce"),
                "caida_min_hist": pd.to_numeric(row.get("Caída Mín %"), errors="coerce"),
                "pos_rango_pct": pd.to_numeric(row.get("Pos. Rango %"), errors="coerce"),
                "estructura_actual": str(row.get("Estructura Actual") or ""),
                "prob_rebote_pct": pd.to_numeric(row.get("Prob. Rebote %"), errors="coerce"),
                "ganadoras_hist": pd.to_numeric(row.get("Ganadoras"), errors="coerce"),
                "repeticiones_hist": pd.to_numeric(row.get("Repeticiones"), errors="coerce"),
                "rojas_hist": pd.to_numeric(row.get("Rojas"), errors="coerce"),
                "amarillas_hist": pd.to_numeric(row.get("Amarillas"), errors="coerce"),
                "verdes_hist": pd.to_numeric(row.get("Verdes"), errors="coerce"),
                "conv_hist": pd.to_numeric(row.get("Conv %"), errors="coerce"),
            }

    for sym, info in list(reg.items()):
        mkt = mapa_mkt.get(sym)
        if not mkt:
            continue
        tk = str(info.get("ticker") or sym[:-4]).upper()
        p_ini = float(info.get("precio_verde") or 0.0)
        p_act = float(mkt["precio_f"])
        if p_ini <= 0:
            info["precio_verde"] = p_act
            p_ini = p_act
        subida_acum = round(((p_act - p_ini) / p_ini) * 100, 2)
        f_verde = _parsear_fecha(info.get("fecha_verde", fecha_hoy))
        dias_trans = max(0, (hoy_dt - f_verde).days)
        estado_prev = str(info.get("estado") or "PENDIENTE").upper()
        perd_info = mapa_perdedoras.get(sym)

        info["ticker"] = tk
        info["precio_actual"] = p_act
        info["subida_real_pct"] = max(float(info.get("subida_real_pct") or 0.0), subida_acum)
        info["subida_24h_dia_pct"] = round(mkt["pct_24h"], 2)
        info["vol_24h_m"] = round(float(mkt.get("vol_total", 0.0)) / 1e6, 2)
        info["dias_desde_verde"] = dias_trans

        if subida_acum >= UMBRAL_GANADORA_PCT or mkt["pct_24h"] >= UMBRAL_GANADORA_PCT:
            if estado_prev != "GANADORA":
                info["estado"] = "GANADORA"
                info["fecha_ganadora"] = fecha_hoy
                info["precio_ganadora"] = p_act
                info["dias_demora"] = dias_trans
                alertas_disparo.append({
                    "ticker": tk,
                    "symbol": sym,
                    "p_ini": p_ini,
                    "p_act": p_act,
                    "subida_acum": subida_acum,
                    "pct_24h": mkt["pct_24h"],
                    "dias": dias_trans,
                })
        elif subida_acum <= UMBRAL_STOP_INVALIDACION_PCT or (perd_info and perd_info["estado_perd"] == "CAÍDA LIBRE"):
            info["estado"] = "INVALIDADA"
        elif dias_trans > VENTANA_MADURACION_DIAS and estado_prev == "PENDIENTE":
            info["estado"] = "EXPIRADA"

        # Enriquecer con historial previo de Excel y frecuencia mensual
        t_info = traz_lookup.get(tk, {})
        f_info = freq_map.get(tk, {})
        app_val = t_info.get("apariciones")
        if pd.isna(app_val):
            app_val = f_info.get("senales_hist", info.get("recurrencia_cazador", 1))
        gan_val = t_info.get("ganadoras_hist", 0)
        gan_val = 0 if pd.isna(gan_val) else int(gan_val)
        rep_val = t_info.get("repeticiones_hist")
        if pd.isna(rep_val):
            rep_val = app_val
        rep_val = max(1, int(rep_val or 1))
        conv_calc = round((gan_val / rep_val) * 100.0, 2) if rep_val > 0 else 0.0

        prob_reb = t_info.get("prob_rebote_pct")
        prob_reb = 0.50 if pd.isna(prob_reb) else float(prob_reb)
        pos_r = t_info.get("pos_rango_pct")
        pos_r = 0.50 if pd.isna(pos_r) else float(pos_r)
        escalo = t_info.get("escalo_color", "")
        estructura = t_info.get("estructura_actual", "")
        color_act = t_info.get("color_actual", "")

        info["apariciones_total"] = int(app_val or 1)
        info["oct_senales"] = int(f_info.get("oct_senales", 0))
        info["nov_senales"] = int(f_info.get("nov_senales", 0))
        info["ganadoras_hist"] = gan_val
        info["conv_calculada_pct"] = conv_calc
        info["prob_rebote_pct"] = round(prob_reb, 3)
        info["pos_rango_pct"] = round(pos_r, 3)
        info["escalo_color"] = escalo
        info["estructura_actual"] = estructura
        info["color_actual"] = color_act
        info["catalogo_historico"] = _catalogar_fila(info)

        if info.get("estado") in ("PENDIENTE", "GANADORA"):
            tec = analizar_tecnico_pre_explosion(ctx["session"], sym)
            if tec.get("ok"):
                info["score_tecnico"] = tec["score_tecnico"]
                info["rsi_1h"] = tec["rsi_1h"]
                info["vol_surge"] = tec["vol_surge"]
                info["estructura_1d"] = tec["estructura_1d"]

            score_tec = float(info.get("score_tecnico", 50.0))
            vol_m = float(info.get("vol_24h_m", 0.0))
            pct_24h = float(info.get("subida_24h_dia_pct", 0.0))
            vol_surge = float(info.get("vol_surge", 1.0))

            # % Prioridad VERDE: filtra falsos verdes y monedas ya estiradas
            p_verde = 35.0
            if info.get("es_oro"):
                p_verde += 10.0
            if dias_trans <= 3:
                p_verde += 14.0
            elif dias_trans <= 7:
                p_verde += 7.0
            if -5.0 <= subida_acum <= 8.0:
                p_verde += 15.0
            elif subida_acum > 15.0:
                p_verde -= 25.0
            if "MONEDA_RESORTE" in info["catalogo_historico"] or "REINCIDENTE" in info["catalogo_historico"]:
                p_verde += 10.0
            if vol_m >= 1.0:
                p_verde += min(10.0, vol_m * 1.5)
            info["prioridad_verde_pct"] = int(max(10, min(99, round(p_verde))))

            # % Evolución RESORTE (AMARILLO): compresión, maduración y reincidencia
            p_resorte = (prob_reb * 45.0) + min(20.0, conv_calc * 0.4)
            if "SÍ" in str(escalo).upper():
                p_resorte += 12.0
            if vol_surge >= 1.2:
                p_resorte += min(12.0, (vol_surge - 1.0) * 15.0)
            if info["apariciones_total"] >= 15:
                p_resorte += 8.0
            if -6.0 <= subida_acum <= 15.0:
                p_resorte += 5.0
            info["evolucion_resorte_pct"] = int(max(10, min(99, round(p_resorte))))

            # % Probabilidad / Convicción ROJO (trading del día)
            p_rojo = (prob_reb * 45.0) + (score_tec * 0.30) + min(15.0, conv_calc * 0.35)
            if vol_m >= 1.0:
                p_rojo += 7.0
            if pct_24h > 18.0:
                p_rojo -= 15.0
            info["prob_rojo_pct"] = int(max(15, min(99, round(p_rojo))))

            activas_ranking.append(info)

    lista_dia = []
    for g in ganadoras_24h:
        sym = g["symbol"]
        en_verdes = sym in reg
        lista_dia.append({
            "symbol": sym,
            "ticker": g["base"],
            "precio": g["precio_f"],
            "subida_24h_pct": round(g["pct_24h"], 2),
            "detectada_previa": en_verdes,
            "es_oro": bool(reg.get(sym, {}).get("es_oro", False)),
        })
    data.setdefault("dias", {})[fecha_hoy] = lista_dia

    base_verde = [c for c in activas_ranking if float(c.get("subida_real_pct", 0.0)) <= 10.0 and float(c.get("subida_24h_dia_pct", 0.0)) <= 15.0]
    if len(base_verde) < 5:
        extras = [c for c in activas_ranking if c not in base_verde]
        base_verde.extend(sorted(extras, key=lambda x: x.get("prioridad_verde_pct", 0), reverse=True)[: 5 - len(base_verde)])

    top_verde = sorted(base_verde, key=lambda x: (x.get("prioridad_verde_pct", 0), x.get("vol_24h_m", 0.0)), reverse=True)[:5]
    top_amarillo = sorted(activas_ranking, key=lambda x: (x.get("evolucion_resorte_pct", 0), x.get("apariciones_total", 0)), reverse=True)[:5]
    top_rojo = sorted(activas_ranking, key=lambda x: (x.get("prob_rojo_pct", 0), x.get("vol_24h_m", 0.0)), reverse=True)[:5]

    activas_ranking.sort(
        key=lambda x: (
            x.get("estado") == "GANADORA",
            x.get("prob_rojo_pct", 0),
            x.get("evolucion_resorte_pct", 0),
        ),
        reverse=True,
    )

    # Construir catálogo completo de monedas históricas + nuevas activas
    catalogo_rows = []
    todos_tickers = set(traz_lookup.keys()) | set(freq_map.keys()) | {str(x.get("ticker", "")).upper() for x in activas_ranking}
    act_by_tk = {str(x.get("ticker", "")).upper(): x for x in activas_ranking}

    for tk in sorted(todos_tickers):
        if not tk or tk == "NAN":
            continue
        t_info = traz_lookup.get(tk, {})
        f_info = freq_map.get(tk, {})
        a_info = act_by_tk.get(tk, {})

        app_v = t_info.get("apariciones")
        if pd.isna(app_v):
            app_v = f_info.get("senales_hist", a_info.get("apariciones_total", 1))
        gan_v = t_info.get("ganadoras_hist", 0)
        gan_v = 0 if pd.isna(gan_v) else int(gan_v)
        rep_v = t_info.get("repeticiones_hist")
        if pd.isna(rep_v):
            rep_v = app_v
        rep_v = max(1, int(rep_v or 1))
        conv_c = round((gan_v / rep_v) * 100.0, 2) if rep_v > 0 else 0.0

        p_base = t_info.get("base_radar")
        p_act_v = a_info.get("precio_actual")
        if p_act_v is None and f"{tk}USDT" in mapa_mkt:
            p_act_v = mapa_mkt[f"{tk}USDT"]["precio_f"]
        ret_real = np.nan
        if pd.notna(p_base) and float(p_base) > 0 and p_act_v and float(p_act_v) > 0:
            ret_real = round(((float(p_act_v) - float(p_base)) / float(p_base)) * 100.0, 2)

        row_dict = {
            "Moneda": tk,
            "Apariciones": int(app_v or 1),
            "Oct_Señales": int(f_info.get("oct_senales", 0)),
            "Nov_Señales": int(f_info.get("nov_senales", 0)),
            "Semanas_Activas": int(f_info.get("semanas_activas_hist", 1)),
            "1ª Fecha": t_info.get("primera_fecha") or f_info.get("primera_fecha_hist") or fecha_hoy,
            "Última Fecha": t_info.get("ultima_fecha") or f_info.get("ultima_fecha_hist") or fecha_hoy,
            "Color Ini": t_info.get("color_ini", ""),
            "Color Actual": t_info.get("color_actual") or a_info.get("color_actual", ""),
            "Escaló Color": t_info.get("escalo_color", ""),
            "Secuencia Colores": t_info.get("secuencia_colores", ""),
            "Ganadoras": gan_v,
            "Conv_Calculada_%": conv_c,
            "$ Base Radar": float(p_base) if pd.notna(p_base) else 0.0,
            "$ Actual": float(p_act_v) if p_act_v else 0.0,
            "Ret_Real_Base_%": ret_real,
            "Pos. Rango %": float(t_info.get("pos_rango_pct")) if pd.notna(t_info.get("pos_rango_pct")) else 0.5,
            "Estructura Actual": t_info.get("estructura_actual") or a_info.get("estructura_1d", ""),
            "Prob. Rebote %": float(t_info.get("prob_rebote_pct")) if pd.notna(t_info.get("prob_rebote_pct")) else 0.5,
        }
        row_dict["Catalogo_Historico"] = _catalogar_fila({
            "apariciones_total": row_dict["Apariciones"],
            "ganadoras_hist": row_dict["Ganadoras"],
            "prob_rebote_pct": row_dict["Prob. Rebote %"],
            "pos_rango_pct": row_dict["Pos. Rango %"],
            "escalo_color": row_dict["Escaló Color"],
            "estructura_actual": row_dict["Estructura Actual"],
        })
        catalogo_rows.append(row_dict)

    catalogo_df = pd.DataFrame(catalogo_rows)
    if not catalogo_df.empty:
        catalogo_df = catalogo_df.sort_values(["Apariciones", "Ganadoras", "Prob. Rebote %"], ascending=False).reset_index(drop=True)

    ctx["perdedoras"] = perdedoras
    ctx["ganadoras_24h"] = ganadoras_24h
    ctx["activas_ranking"] = activas_ranking
    ctx["alertas_disparo"] = alertas_disparo
    ctx["top_verde"] = top_verde
    ctx["top_amarillo"] = top_amarillo
    ctx["top_rojo"] = top_rojo
    ctx["catalogo_df"] = catalogo_df
    return ctx

def paso_4_dictamen_ia(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 4/6] Generando dictamen IA y resumen para Matriz Central...")
    activas = ctx.get("activas_ranking", [])
    perdedoras = ctx.get("perdedoras", [])
    ganadoras_24h = ctx.get("ganadoras_24h", [])
    top_verde = ctx.get("top_verde", [])
    top_amarillo = ctx.get("top_amarillo", [])
    top_rojo = ctx.get("top_rojo", [])
    top_pre = top_rojo or activas[:6]

    rebotes_perd = [p["base"] for p in perdedoras if p.get("estado_perd") == "ZONA DE PISO / REBOTE"]
    caidas_libres = [p["base"] for p in perdedoras if p.get("estado_perd") == "CAÍDA LIBRE"]
    dictamen = (
        f"Verde top: {', '.join(x.get('ticker', '') for x in top_verde[:3]) or '-'} | "
        f"Resorte amarillo: {', '.join(x.get('ticker', '') for x in top_amarillo[:3]) or '-'} | "
        f"Rojo trading: {', '.join(x.get('ticker', '') for x in top_rojo[:3]) or '-'}."
    )
    if GEMINI_API_KEY and genai is not None and top_pre:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            lineas_resumen = [
                f"- {x.get('ticker')}: prio_verde={x.get('prioridad_verde_pct', 0)}%, "
                f"resorte={x.get('evolucion_resorte_pct', 0)}%, prob_rojo={x.get('prob_rojo_pct', 0)}%, "
                f"cat={x.get('catalogo_historico', '')}, var_verde={x.get('subida_real_pct', 0):+.2f}%"
                for x in top_pre
            ]
            prompt = (
                "Analista cuantitativo Binance Spot (Pre-Explosión Etapa 2). Resume en máximo 2 líneas qué monedas "
                "destacan en Verde (prioridad), Amarillo (resorte) y Rojo (trading del día) sin FOMO:\n"
                + "\n".join(lineas_resumen)
            )
            for mod in MODELOS_GEMINI:
                try:
                    res = client.models.generate_content(model=mod, contents=prompt)
                    if res and res.text:
                        dictamen = " ".join(res.text.strip().splitlines())[:240]
                        break
                except Exception:
                    continue
        except Exception as e:
            log.warning(f"Fallback Gemini Pre-Explosión: {e}")

    resumen_matriz = {
        "verde_top5": [
            {
                "moneda": x.get("ticker"),
                "prioridad_pct": x.get("prioridad_verde_pct"),
                "precio_actual": x.get("precio_actual"),
                "desde_verde_pct": x.get("subida_real_pct"),
                "catalogo": x.get("catalogo_historico"),
            }
            for x in top_verde
        ],
        "amarillo_resorte_top5": [
            {
                "moneda": x.get("ticker"),
                "evolucion_resorte_pct": x.get("evolucion_resorte_pct"),
                "precio_actual": x.get("precio_actual"),
                "var_24h_pct": x.get("subida_24h_dia_pct"),
                "catalogo": x.get("catalogo_historico"),
            }
            for x in top_amarillo
        ],
        "rojo_trading_top5": [
            {
                "moneda": x.get("ticker"),
                "probabilidad_pct": x.get("prob_rojo_pct"),
                "precio_actual": x.get("precio_actual"),
                "var_24h_pct": x.get("subida_24h_dia_pct"),
                "catalogo": x.get("catalogo_historico"),
            }
            for x in top_rojo
        ],
    }

    reporte = {
        "actualizado_art": _extraer_dt_art(ctx).strftime("%Y-%m-%d %H:%M:%S ART"),
        "total_en_registro": len(ctx["data_ganadoras"].get("registro_verdes", {})),
        "total_catalogo": int(len(ctx.get("catalogo_df", []))),
        "total_activas": len(activas),
        "ganadoras_hoy": len(ganadoras_24h),
        "diagnostico_ia": dictamen,
        "resumen_matriz": resumen_matriz,
        "top_verde": top_verde,
        "top_amarillo": top_amarillo,
        "top_rojo": top_rojo,
        "top_pre_explosion": top_pre,
        "perdedoras_vigiladas": perdedoras[:7],
        "alertas_disparo_registro": ctx.get("alertas_disparo", []),
        "perdedoras_piso_rebote": rebotes_perd[:4],
        "perdedoras_caida_libre": caidas_libres[:4],
    }
    try:
        with open(HISTORIAL_GANADORAS_FILE, "w", encoding="utf-8") as f:
            json.dump(ctx["data_ganadoras"], f, ensure_ascii=False, indent=2)
        with open(REPORTE_IA_PRE_FILE, "w", encoding="utf-8") as f:
            json.dump(reporte, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error guardando JSONs de Pre-Explosión: {e}")
    ctx["reporte_pre"] = reporte
    return ctx

def paso_5_actualizar_excel(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        return ctx
    log.info("[PASO 5/6] Actualizando Excel completo AUDITORIA_PRE_EXPLOSION.xlsx...")
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "0_RESUMEN_VER_AMA_ROJ"
    ws1 = wb.create_sheet("1_PRE_EXPLOSION_ACTIVO")
    ws2 = wb.create_sheet("2_PERDEDORAS_CRUCE")
    ws3 = wb.create_sheet("3_CATALOGO_339_MONEDAS")
    ws4 = wb.create_sheet("4_REGISTRO_MAESTRO")

    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _estilo_encabezado(ws, headers):
        for ci, h in enumerate(headers, 1):
            c = ws.cell(1, ci, h)
            c.fill, c.font, c.border = hdr_fill, hdr_font, border
            c.alignment = Alignment(horizontal="center", vertical="center")

    # Hoja 0: Resumen Verde / Amarillo / Rojo
    headers_0 = ["Bloque", "Rank", "Moneda", "Precio Actual ($)", "Desde Verde (%)", "Var 24h (%)", "Score / Prob. (%)", "Catálogo Histórico"]
    _estilo_encabezado(ws0, headers_0)
    r_idx = 2
    for bloque_nom, lista_b, campo_pct in [
        ("VERDE (Prioridad)", ctx.get("top_verde", []), "prioridad_verde_pct"),
        ("AMARILLO (Resorte)", ctx.get("top_amarillo", []), "evolucion_resorte_pct"),
        ("ROJO (Trading Día)", ctx.get("top_rojo", []), "prob_rojo_pct"),
    ]:
        for rk, it in enumerate(lista_b[:5], 1):
            ws0.cell(r_idx, 1, bloque_nom)
            ws0.cell(r_idx, 2, rk)
            ws0.cell(r_idx, 3, it.get("ticker"))
            c_p = ws0.cell(r_idx, 4, float(it.get("precio_actual") or 0.0))
            c_sv = ws0.cell(r_idx, 5, round(float(it.get("subida_real_pct") or 0.0) / 100.0, 4))
            c_v24 = ws0.cell(r_idx, 6, round(float(it.get("subida_24h_dia_pct") or 0.0) / 100.0, 4))
            ws0.cell(r_idx, 7, int(it.get(campo_pct) or 0))
            ws0.cell(r_idx, 8, it.get("catalogo_historico", ""))
            c_p.number_format = "$#,##0.00000"
            c_sv.number_format = "+0.00%;-0.00%;0.00%"
            c_v24.number_format = "+0.00%;-0.00%;0.00%"
            for ci in range(1, 9):
                ws0.cell(r_idx, ci).font = body_font
                ws0.cell(r_idx, ci).border = border
            r_idx += 1

    # Hoja 1: Activos enriquecidos
    headers_1 = [
        "Ticker", "Fecha Verde", "Estado", "Precio Verde ($)", "Precio Actual ($)",
        "Subida Desde Verde (%)", "Var 24h (%)", "Apariciones", "Oct", "Nov",
        "Ganadoras Hist.", "Escaló Color", "Prioridad Verde (%)",
        "Evolución Resorte (%)", "Prob. Rojo (%)", "Catálogo Histórico"
    ]
    _estilo_encabezado(ws1, headers_1)
    for idx, it in enumerate(ctx.get("activas_ranking", [])[:200], 2):
        ws1.cell(idx, 1, it.get("ticker"))
        ws1.cell(idx, 2, it.get("fecha_verde"))
        ws1.cell(idx, 3, it.get("estado"))
        c_pi = ws1.cell(idx, 4, float(it.get("precio_verde") or 0.0))
        c_pa = ws1.cell(idx, 5, float(it.get("precio_actual") or 0.0))
        c_sub = ws1.cell(idx, 6, round(float(it.get("subida_real_pct") or 0.0) / 100.0, 4))
        c_24 = ws1.cell(idx, 7, round(float(it.get("subida_24h_dia_pct") or 0.0) / 100.0, 4))
        ws1.cell(idx, 8, int(it.get("apariciones_total") or 1))
        ws1.cell(idx, 9, int(it.get("oct_senales") or 0))
        ws1.cell(idx, 10, int(it.get("nov_senales") or 0))
        ws1.cell(idx, 11, int(it.get("ganadoras_hist") or 0))
        ws1.cell(idx, 12, it.get("escalo_color", ""))
        ws1.cell(idx, 13, int(it.get("prioridad_verde_pct") or 50))
        ws1.cell(idx, 14, int(it.get("evolucion_resorte_pct") or 50))
        ws1.cell(idx, 15, int(it.get("prob_rojo_pct") or 50))
        ws1.cell(idx, 16, it.get("catalogo_historico", ""))
        c_pi.number_format = "$#,##0.00000"
        c_pa.number_format = "$#,##0.00000"
        c_sub.number_format = "+0.00%;-0.00%;0.00%"
        c_24.number_format = "+0.00%;-0.00%;0.00%"
        for ci in range(1, 17):
            ws1.cell(idx, ci).font = body_font
            ws1.cell(idx, ci).border = border

    # Hoja 2: Perdedoras cruce
    headers_2 = ["Ticker", "Precio Actual ($)", "Var 24h (%)", "Pos. Rango 24h (%)", "Clasificación", "Volumen Total ($)"]
    _estilo_encabezado(ws2, headers_2)
    for idx, p in enumerate(ctx.get("perdedoras", []), 2):
        ws2.cell(idx, 1, p.get("base"))
        c_p = ws2.cell(idx, 2, float(p.get("precio_f") or 0.0))
        c_v = ws2.cell(idx, 3, round(float(p.get("pct_24h") or 0.0) / 100.0, 4))
        c_r = ws2.cell(idx, 4, round(float(p.get("pos_rango_24h") or 0.5), 4))
        ws2.cell(idx, 5, p.get("estado_perd", ""))
        c_vol = ws2.cell(idx, 6, float(p.get("vol_total") or 0.0))
        c_p.number_format = "$#,##0.00000"
        c_v.number_format = "+0.00%;-0.00%;0.00%"
        c_r.number_format = "0.0%"
        c_vol.number_format = "$#,##0"
        for ci in range(1, 7):
            ws2.cell(idx, ci).font = body_font
            ws2.cell(idx, ci).border = border

    # Hoja 3: Catálogo completo histórico (339 monedas)
    cat_df = ctx.get("catalogo_df", pd.DataFrame())
    headers_3 = [
        "Moneda", "Catálogo Histórico", "Apariciones", "Oct_Señales", "Nov_Señales",
        "Semanas_Activas", "1ª Fecha", "Última Fecha", "Color Actual", "Escaló Color",
        "Ganadoras", "Conv_Calculada_%", "$ Base Radar", "$ Actual", "Ret_Real_Base_%",
        "Prob. Rebote %", "Estructura Actual", "Secuencia Colores"
    ]
    _estilo_encabezado(ws3, headers_3)
    if not cat_df.empty:
        for idx, (_, row) in enumerate(cat_df.iterrows(), 2):
            ws3.cell(idx, 1, row.get("Moneda"))
            ws3.cell(idx, 2, row.get("Catalogo_Historico"))
            ws3.cell(idx, 3, int(row.get("Apariciones") or 1))
            ws3.cell(idx, 4, int(row.get("Oct_Señales") or 0))
            ws3.cell(idx, 5, int(row.get("Nov_Señales") or 0))
            ws3.cell(idx, 6, int(row.get("Semanas_Activas") or 1))
            ws3.cell(idx, 7, str(row.get("1ª Fecha") or ""))
            ws3.cell(idx, 8, str(row.get("Última Fecha") or ""))
            ws3.cell(idx, 9, str(row.get("Color Actual") or ""))
            ws3.cell(idx, 10, str(row.get("Escaló Color") or ""))
            ws3.cell(idx, 11, int(row.get("Ganadoras") or 0))
            c_cv = ws3.cell(idx, 12, round(float(row.get("Conv_Calculada_%") or 0.0) / 100.0, 4))
            c_br = ws3.cell(idx, 13, float(row.get("$ Base Radar") or 0.0))
            c_ac = ws3.cell(idx, 14, float(row.get("$ Actual") or 0.0))
            ret_v = row.get("Ret_Real_Base_%")
            c_rt = ws3.cell(idx, 15, round(float(ret_v) / 100.0, 4) if pd.notna(ret_v) else None)
            c_pr = ws3.cell(idx, 16, round(float(row.get("Prob. Rebote %") or 0.5), 4))
            ws3.cell(idx, 17, str(row.get("Estructura Actual") or ""))
            ws3.cell(idx, 18, str(row.get("Secuencia Colores") or ""))
            c_cv.number_format = "0.0%"
            c_br.number_format = "$#,##0.00000"
            c_ac.number_format = "$#,##0.00000"
            if c_rt.value is not None:
                c_rt.number_format = "+0.00%;-0.00%;0.00%"
            c_pr.number_format = "0.0%"
            for ci in range(1, 19):
                ws3.cell(idx, ci).font = body_font
                ws3.cell(idx, ci).border = border

    # Hoja 4: Registro Maestro histórico acumulado
    reg_hist = ctx.get("hist_excel", {}).get("registro_maestro", pd.DataFrame())
    if not reg_hist.empty:
        cols_reg = list(reg_hist.columns[:25])
        _estilo_encabezado(ws4, cols_reg)
        for idx, (_, row) in enumerate(reg_hist.iterrows(), 2):
            for ci, col_n in enumerate(cols_reg, 1):
                val = row.get(col_n)
                c = ws4.cell(idx, ci, None if pd.isna(val) else val)
                c.font = body_font
                c.border = border
    else:
        _estilo_encabezado(ws4, ["Fecha", "Moneda", "Precio", "Var 24h (%)", "Detectada Previa"])
        hoy_lista = ctx.get("data_ganadoras", {}).get("dias", {}).get(ctx.get("fecha_hoy", ""), [])
        for idx, g in enumerate(hoy_lista, 2):
            ws4.cell(idx, 1, ctx.get("fecha_hoy", ""))
            ws4.cell(idx, 2, g.get("ticker", ""))
            ws4.cell(idx, 3, float(g.get("precio") or 0.0))
            ws4.cell(idx, 4, round(float(g.get("subida_24h_pct") or 0.0) / 100.0, 4))
            ws4.cell(idx, 5, "SÍ" if g.get("detectada_previa") else "NO")

    for ws in wb.worksheets:
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            ws.column_dimensions[letter].width = 18

    wb.save(EXCEL_PRE_FILE)
    ctx["excel_pre_path"] = EXCEL_PRE_FILE
    return ctx

def _enviar_telegram(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if tid:
        payload["message_thread_id"] = tid
    try:
        r = requests.post(url, json=payload, timeout=15).json()
        if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
            payload.pop("message_thread_id", None)
            requests.post(url, json=payload, timeout=15)
    except Exception as e:
        log.warning(f"Error enviando Telegram: {e}")

def _enviar_documento_telegram(ruta_archivo: str, caption: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(ruta_archivo):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    data = {
        "chat_id": TELEGRAM_CHAT_ID,
        "caption": caption[:1020],
        "parse_mode": "HTML",
    }
    if tid:
        data["message_thread_id"] = tid
    try:
        with open(ruta_archivo, "rb") as f:
            r = requests.post(url, data=data, files={"document": f}, timeout=25).json()
            if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
                data.pop("message_thread_id", None)
                f.seek(0)
                requests.post(url, data=data, files={"document": f}, timeout=25)
    except Exception as e:
        log.warning(f"Error enviando documento Telegram: {e}")

def _formatear_bloque_lista(titulo: str, items: list, campo_pct: str, etiqueta_pct: str) -> str:
    lineas = [f"{titulo}\n"]
    if not items:
        lineas.append("• <i>Sin monedas en este bloque en este ciclo.</i>\n")
        return "\n".join(lineas)
    for idx, it in enumerate(items[:5], 1):
        tk = html.escape(str(it.get("ticker", "")))
        p_txt = formatear_precio(it.get("precio_actual"))
        pct_val = int(it.get(campo_pct, 0))
        sub_v = float(it.get("subida_real_pct", 0.0))
        v24 = float(it.get("subida_24h_dia_pct", 0.0))
        cat = html.escape(str(it.get("catalogo_historico", "")))
        u_tr = f"https://www.binance.com/es/trade/{tk}_USDT"
        lineas.append(
            f"{idx}. <b>{tk}</b> | {etiqueta_pct}: <b>{pct_val}%</b> | "
            f"<code>{p_txt}</code> (Verde {sub_v:+.1f}% | 24h {v24:+.1f}%) • <a href=\"{u_tr}\">Spot</a>\n"
            f"   <i>{cat}</i>"
        )
    return "\n".join(lineas) + "\n"

def paso_6_notificar_telegram(ctx: dict) -> dict:
    if not ctx.get("mercado_ok"):
        log.error("Sin datos de mercado de Binance; se omite notificación.")
        return ctx
    log.info("[PASO 6/6] Enviando bloques ordenados y Excel completo a Telegram...")
    dt_art = _extraer_dt_art(ctx)
    reporte = ctx.get("reporte_pre", {})
    ts_txt = dt_art.strftime("%Y-%m-%d %H:%M ART")

    msg_verde = _formatear_bloque_lista(
        f"🟢 <b>PRE-EXPLOSIÓN (1/3) • VERDE FUERA DE RADAR (TOP 5)</b>\n🗓️ <code>{ts_txt}</code>",
        ctx.get("top_verde", []),
        "prioridad_verde_pct",
        "Prioridad"
    )
    msg_amarillo = _formatear_bloque_lista(
        f"🟡 <b>PRE-EXPLOSIÓN (2/3) • EVOLUCIÓN RESORTE (TOP 5)</b>\n🗓️ <code>{ts_txt}</code>",
        ctx.get("top_amarillo", []),
        "evolucion_resorte_pct",
        "Resorte"
    )
    msg_rojo = _formatear_bloque_lista(
        f"🔴 <b>PRE-EXPLOSIÓN (3/3) • TRADING DEL DÍA (TOP 5)</b>\n🗓️ <code>{ts_txt}</code>",
        ctx.get("top_rojo", []),
        "prob_rojo_pct",
        "Prob."
    ) + f"\n<i>{html.escape(reporte.get('diagnostico_ia', ''))}</i>"

    _enviar_telegram(msg_verde)
    _enviar_telegram(msg_amarillo)
    _enviar_telegram(msg_rojo)

    excel_path = ctx.get("excel_pre_path") or EXCEL_PRE_FILE
    _enviar_documento_telegram(
        excel_path,
        f"📎 <b>{html.escape(EXCEL_PRE_FILE)}</b>\n🔄 Corte: <code>{ts_txt}</code> | "
        f"Catálogo: <b>{reporte.get('total_catalogo', 0)}</b> monedas | "
        f"Verde/Amarillo/Rojo listos para Matriz Central."
    )
    return ctx

# ==============================================================================
# 6. ORQUESTADOR EN CADENA
# ==============================================================================
def ejecutar_cadena(pipeline: list, dt_art: datetime) -> dict:
    estado = {"dt_art": dt_art, "mercado_ok": True}
    for paso in pipeline:
        estado = paso(estado)
        if not estado.get("mercado_ok", True):
            break
    return estado

def main():
    dt_art = ahora_art()
    log.info(f"Iniciando cadena bot_pre_explosion ({dt_art.strftime('%Y-%m-%d %H:%M:%S')} ART)...")
    pipeline = [
        paso_1_hidratar_registro,
        paso_2_obtener_mercado,
        paso_3_evaluar_verdes_y_perdedoras,
        paso_4_dictamen_ia,
        paso_5_actualizar_excel,
        paso_6_notificar_telegram,
    ]
    ejecutar_cadena(pipeline, dt_art)
    log.info("Cadena bot_pre_explosion finalizada correctamente.")

if __name__ == "__main__":
    main()
