import copy
import html
import json
import os
import re
import subprocess
import sys
import time
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from decimal import Decimal, ROUND_DOWN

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
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

try:
  from google import genai
except Exception:
  genai = None

# ==============================================================================
# CONFIGURACIÓN GLOBAL Y VARIABLES DE ENTORNO
# ==============================================================================
try:
  from datetime import timezone as _tz_cls
except ImportError:
  _tz_cls = None
TZ_ART = _tz_cls(timedelta(hours=-3)) if _tz_cls else None
TELEGRAM_BOT_TOKEN = (
    os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or ""
).strip()

_raw_chat_id = (
    os.getenv("TELEGRAM_CHAT_ID")
    or os.getenv("CHAT_ID")
    or "-1003937091631"
).strip()
if _raw_chat_id.isdigit():
  TELEGRAM_CHAT_ID = f"-100{_raw_chat_id}"
elif _raw_chat_id.startswith("-") and not _raw_chat_id.startswith("-100"):
  TELEGRAM_CHAT_ID = f"-100{_raw_chat_id.lstrip('-')}"
else:
  TELEGRAM_CHAT_ID = _raw_chat_id or "-1003937091631"

_raw_topic_tactico = (
    os.getenv("TOPIC_ID_TACTICO") or os.getenv("TOPIC_ID_CAZADOR") or "4"
).strip()
TELEGRAM_TOPIC_ID = (
    _raw_topic_tactico
    if (_raw_topic_tactico.isdigit() and int(_raw_topic_tactico) > 1)
    else "4"
)

GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()
BASE_URL_NETLIFY = "https://gregarious-frangollo-0346c5.netlify.app"

# ==============================================================================
# PARÁMETROS AUTOMÁTICOS DE EJECUCIÓN TÁCTICA (LIMIT CEBO + CONFIRMACIÓN)
# ==============================================================================
CAPITAL_OPERACION_USDT = float(os.getenv("CAPITAL_OPERACION_USDT") or "100.0")
PCT_CEBO = float(os.getenv("PCT_CEBO") or "0.40")
PCT_CONFIRMACION = float(os.getenv("PCT_CONFIRMACION") or "0.60")
_EXCHANGE_FILTERS_CACHE = {}

HISTORIAL_FILE = "historial_perlas.json"
HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
MAESTRO_BASE_FILE = "CAZADOR_TACTICO_MAESTRO_UNIFICADO.xlsx"
PRECISION_V3_FILE = "CAZADOR_TACTICO_PRECISION_V3.xlsx"
EXCEL_TACTICO_FILE = "HISTORICO_CAZADOR_TACTICO.xlsx"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"

MODELOS_GEMINI_TACTICO = ["gemini-2.5-flash", "gemini-2.5-flash-lite"]

BENCHMARK_CONVERSION = {
    "RECURRENCIA_3_MAS_ESCALADA": 69.8,
    "ESCALADA_COLOR_SI": 67.2,
    "CONFLUENCIA_CAZADOR_PRE": 65.5,
    "SOLO_PRE_EXPLOSION": 47.3,
    "VERDE_INICIAL_TODAS": 43.2,
    "SIN_ESCALADA_NO": 20.6,
    "APARICION_SOLA_1": 6.5,
}

LEYES_CONFIG = {
    "CAIDA_24H_MAX_PCT": -6.5,
    "DD_MAX_VERDE_PCT": -4.5,
    "DD_INVALIDACION_PCT": -9.5,
    "RECURRENCIA_MIN_PASE": 3,
    "DIST_MIN_1D_MIN_PCT": 0.2,
    "POS_RANGO_1D_MAX_VERDE": 74.0,
    "POS_RANGO_1D_MAX_REINCIDENTE": 80.0,
    "POS_RANGO_MIN_ROJO": 30.0,
    "POS_RANGO_MAX_ROJO": 92.0,
    "TOP_IA_PRESELECCION": 12,
    "TOP_FINAL_VERDE": 5,
    "CUPO_MAX_MODO2": 4,
    "VENTANA_VERDE_MAX_DIAS": 25,
    "VENTANA_AMARILLO_RECIENTE_DIAS": 7,
}

EXCL_RADAR = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "BUSD", "USD1",
    "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG",
    "USDS", "PYUSD", "PAXG", "XAUT", "GBP", "TRY", "BRL", "ARS", "BTC", "ETH",
    "SOL", "ADA", "XRP", "DOGE", "TRX", "SHIB", "AVAX", "LINK", "BNB", "DOT",
    "NEAR", "SUI", "PEPE", "UNI", "HBAR", "FIL", "XLM", "ATOM", "ICP", "AAVE",
    "LTC", "BCH", "ETC", "APT", "ARB", "OP", "INJ", "RENDER", "TON", "SEI",
    "TIA", "STX", "IMX", "VET", "ALGO", "GRT", "THETA", "FTM", "RUNE", "MKR",
    "LDO", "KAS", "TAO", "FET", "WIF", "BONK", "FLOKI", "ENA", "WLD", "ONDO",
    "JUP", "PYTH", "STRK", "ZK", "EIGEN",
}

MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}


def ahora_art():
  return datetime.now(TZ_ART) if TZ_ART is not None else datetime.now()


def _parsear_fecha_excel(val):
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


def es_token_accion_o_estancado(base, precio_f, cambio_f, vol_f, es_confluencia):
  b = (base or "").upper()
  # Excluir acciones tokenizadas / xStocks (suelen terminar en B o X y cotizar alto sin movimiento real)
  if re.match(r"^[A-Z]{2,6}[BX]$", b) and precio_f >= 20.0:
    return True
  # En radar verde nuevo (sin confluencia), evitar precios altos o variación exactamente 0.00% sin movimiento
  if not es_confluencia and precio_f >= 25.0:
    return True
  if not es_confluencia and abs(cambio_f) < 0.05 and vol_f < 2_500_000:
    return True
  return False


# ==============================================================================
# CONEXIÓN BINANCE Y ANÁLISIS TÉCNICO
# ==============================================================================
def crear_sesion_binance():
  s = requests.Session()
  s.headers.update({
      "User-Agent": "Mozilla/5.0",
      "Accept": "application/json",
      "Cache-Control": "no-cache",
  })
  return s


def obtener_datos_binance(session):
  activos, tickers = set(), []
  for url in [
      "https://api.binance.com/api/v3/exchangeInfo",
      "https://data-api.binance.vision/api/v3/exchangeInfo",
  ]:
    try:
      r = session.get(url, timeout=12)
      if r.status_code == 200:
        for s in r.json().get("symbols", []):
          if (
              s.get("status") == "TRADING"
              and s.get("isSpotTradingAllowed", True)
              and s.get("quoteAsset") == "USDT"
          ):
            sym = s["symbol"]
            activos.add(sym)
            try:
              filtros = s.get("filters", [])
              tk_sz = next(
                  (
                      f["tickSize"]
                      for f in filtros
                      if f.get("filterType") == "PRICE_FILTER"
                  ),
                  "0.00001",
              )
              st_sz = next(
                  (
                      f["stepSize"]
                      for f in filtros
                      if f.get("filterType") == "LOT_SIZE"
                  ),
                  "0.1",
              )
              _EXCHANGE_FILTERS_CACHE[sym] = (
                  Decimal(tk_sz).normalize(),
                  Decimal(st_sz).normalize(),
              )
            except Exception:
              pass
        if activos:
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


def analizar_historia_y_tecnico(session, symbol):
  for base_url in [
      "https://api.binance.com",
      "https://data-api.binance.vision",
  ]:
    try:
      r1d = session.get(
          f"{base_url}/api/v3/klines",
          params={"symbol": symbol, "interval": "1d", "limit": 120},
          timeout=8,
      )
      r4h = session.get(
          f"{base_url}/api/v3/klines",
          params={"symbol": symbol, "interval": "4h", "limit": 36},
          timeout=7,
      )
      r1h = session.get(
          f"{base_url}/api/v3/klines",
          params={"symbol": symbol, "interval": "1h", "limit": 25},
          timeout=7,
      )
      r15m = session.get(
          f"{base_url}/api/v3/klines",
          params={"symbol": symbol, "interval": "15m", "limit": 10},
          timeout=7,
      )
      if r1d.status_code == 200 and r1h.status_code == 200 and r15m.status_code == 200:
        k1d, k1h, k15m = r1d.json(), r1h.json(), r15m.json()
        k4h = r4h.json() if r4h.status_code == 200 else []
        if len(k1d) < 15 or len(k1h) < 12:
          continue

        c1d = [float(x[4]) for x in k1d]
        l1d = [float(x[3]) for x in k1d]
        h1d = [float(x[2]) for x in k1d]
        v1d = [float(x[7]) for x in k1d]

        p_act = c1d[-1]
        min_hist = min(l1d)
        max_hist = max(h1d)
        dist_min_pct = (
            round(((p_act - min_hist) / min_hist) * 100, 1)
            if min_hist > 0
            else 0.0
        )
        rango_hist = max_hist - min_hist
        pos_rango_pct = (
            round(((p_act - min_hist) / rango_hist) * 100, 1)
            if rango_hist > 0
            else 50.0
        )
        caida_3d_pct = (
            round(((c1d[-1] - c1d[-4]) / c1d[-4]) * 100, 2)
            if len(c1d) >= 4 and c1d[-4] > 0
            else 0.0
        )

        vol_1d_rec = sum(v1d[-3:]) / 3.0
        vol_1d_base = sum(v1d[-23:-3]) / 20.0 if len(v1d) >= 23 else vol_1d_rec
        vol_1d_ratio = round(vol_1d_rec / vol_1d_base, 2) if vol_1d_base > 0 else 1.0

        if caida_3d_pct <= -15.0:
          estructura_1d = "Caída Libre 1d"
        elif pos_rango_pct <= 40:
          estructura_1d = "Suelo / Base 1d"
        elif pos_rango_pct <= 68:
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
            elif rat_fib < 0.05:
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
        vela_agotada = var_1h >= 12.5 or pos_rango_pct > LEYES_CONFIG["POS_RANGO_MAX_ROJO"]

        v_rec = sum(float(x[7]) for x in k1h[-2:]) / 2.0
        v_prev = sum(float(x[7]) for x in k1h[-12:-2]) / 10.0 if len(k1h) >= 12 else v_rec
        vol_surge = round(v_rec / v_prev, 2) if v_prev > 0 else 1.0

        prob = 24.0
        prob += 28 if vol_surge >= 1.5 else (20 if vol_surge >= 1.15 else (14 if vol_surge >= 0.90 else 5))
        prob += 15 if vol_1d_ratio >= 1.15 else (10 if vol_1d_ratio >= 0.85 else 3)
        if cl1h > ema7 > ema21:
          ema_est, prob = "Alcista (P>EMA7>EMA21)", prob + 18
        elif cl1h > ema7:
          ema_est, prob = "Cruce Inicial (>EMA7)", prob + 12
        else:
          ema_est, prob = "Acumulando Base", prob + 8
        prob += 12 if 40.0 <= rsi_1h <= 70.0 else (8 if 32.0 <= rsi_1h < 40.0 else 3)
        prob += 10 if (var_1h > 0.0 and var_15m >= 0.0) else (5 if var_1h >= -1.0 else 1)
        if not fib_sano:
          prob -= 6
        if estructura_1d == "Caída Libre 1d":
          prob -= 25

        return {
            "ok": True,
            "probabilidad_pct": min(98, max(15, int(round(prob)))),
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
            "vela_agotada": vela_agotada,
        }
    except Exception:
      continue
  return {"ok": False, "probabilidad_pct": 0}


# ==============================================================================
# MEMORIA, CONFLUENCIA Y CLASIFICACIÓN
# ==============================================================================
def cargar_mapa_pre_explosion():
  mapa_pre = {}
  if os.path.exists(HISTORIAL_GANADORAS_FILE):
    try:
      with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
        dg = json.load(f)
      if isinstance(dg, dict):
        for sym, info in (dg.get("registro_verdes") or {}).items():
          tk = str(info.get("ticker") or (sym[:-4] if sym.endswith("USDT") else sym)).strip().upper()
          if tk and not re.match(r"^\d+(\.\d+)?$", tk):
            mapa_pre[tk] = {
                "en_pre_explosion": True,
                "ganadora_30d": True,
                "fecha_verde": str(info.get("fecha_verde") or "")[:10],
                "subida_real_pct": float(info.get("subida_real_pct") or 0.0),
            }
    except Exception as e:
      print(f"⚠️ Error leyendo {HISTORIAL_GANADORAS_FILE}: {e}")
  return mapa_pre


def cargar_historial():
  hoy = ahora_art().strftime("%Y-%m-%d")
  base = {
      "fecha": hoy,
      "mencionadas": {},
      "resumen_dia": [],
      "ultimo_envio_excel": "",
      "posta": {},
      "graduadas_pre_explosion": {},
      "historial_completo": {},
  }
  if os.path.exists(HISTORIAL_FILE):
    try:
      with open(HISTORIAL_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)
      base["ultimo_envio_excel"] = data.get("ultimo_envio_excel", "")
      base["historial_completo"] = (
          data.get("historial_completo")
          if isinstance(data.get("historial_completo"), dict)
          else {}
      )
      base["posta"] = data.get("posta") if isinstance(data.get("posta"), dict) else {}
      base["graduadas_pre_explosion"] = (
          data.get("graduadas_pre_explosion")
          if isinstance(data.get("graduadas_pre_explosion"), dict)
          else {}
      )
      if data.get("fecha") == hoy:
        base["mencionadas"] = data.get("mencionadas", {})
        base["resumen_dia"] = data.get("resumen_dia", [])
    except Exception as e:
      print(f"⚠️ Error cargando {HISTORIAL_FILE}: {e}")
  return base


def guardar_historial(historial):
  try:
    with open(HISTORIAL_FILE, "w", encoding="utf-8") as f:
      json.dump(historial, f, ensure_ascii=False, indent=2)
  except Exception as e:
    print(f"⚠️ Error guardando historial: {e}")


def _conv_historica_estimada(rep_ef, etapa, en_confluencia):
  if rep_ef >= 3 and etapa >= 2:
    return BENCHMARK_CONVERSION["RECURRENCIA_3_MAS_ESCALADA"]
  if etapa >= 2:
    return BENCHMARK_CONVERSION["ESCALADA_COLOR_SI"]
  if en_confluencia:
    return BENCHMARK_CONVERSION["CONFLUENCIA_CAZADOR_PRE"]
  if rep_ef >= 2:
    return BENCHMARK_CONVERSION["VERDE_INICIAL_TODAS"]
  return BENCHMARK_CONVERSION["APARICION_SOLA_1"]


def ejecutar_posta_colores(session, tickers, activos, historial, mapa_pre):
  menc = historial.get("mencionadas", {})
  for sym in list(menc.keys()):
    menc[sym] -= 1
    if menc[sym] <= 0:
      del menc[sym]

  hist_comp = historial.get("historial_completo", {})
  rep_map = Counter(
      str(r.get("ticker") or "").strip().upper()
      for r in hist_comp.values()
      if r.get("ticker")
  )

  mapa = {}
  cand = []
  for t in tickers:
    sym = t.get("symbol", "")
    if not sym.endswith("USDT") or sym not in activos:
      continue
    base = sym[:-4]
    if base in EXCL_RADAR or not re.match(r"^[A-Z0-9]+$", base):
      continue
    try:
      p = float(t["lastPrice"])
      chg = float(t["priceChangePercent"])
      vol = float(t["quoteVolume"])
      hi = float(t["highPrice"])
      lo = float(t["lowPrice"])
      if p <= 0:
        continue
      pres = (vol / 1_000_000) / max(((hi - lo) / p) * 100, 1.0)
      es_con = bool(base in mapa_pre or rep_map.get(base, 0) >= 2)
      it = {
          "symbol": sym,
          "base": base,
          "precio_f": p,
          "cambio_f": chg,
          "vol_f": vol,
          "high_f": hi,
          "low_f": lo,
          "presion": pres,
          "es_repesca": es_con,
      }
      mapa[sym] = it
      if es_token_accion_o_estancado(base, p, chg, vol, es_con):
        continue
      if sym not in menc and (
          (0.0000001 <= p < 25.0 and 300_000 <= vol <= 120_000_000 and -6.5 <= chg <= 16.0)
          or (es_con and 50_000 <= vol <= 300_000_000 and -10.0 <= chg <= 25.0)
      ):
        cand.append(it)
    except Exception:
      continue

  posta = historial.get("posta", {})
  hoy_iso = ahora_art().strftime("%Y-%m-%d")
  hoy_corta = ahora_art().strftime("%d/%m")
  alertas = []

  for sym in list(posta.keys()):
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
    etapa = int(info.get("etapa", 1))
    if var_seq <= LEYES_CONFIG["DD_INVALIDACION_PCT"] or tec.get("estructura_1d") == "Caída Libre 1d":
      del posta[sym]
      continue
    if etapa == 1 and var_seq >= -4.5 and tec["rsi_1h"] <= 75.0:
      etapa = 2
      if not info.get("alerta_a2"):
        info["alerta_a2"] = True
        alertas.append({
            "base": sym[:-4],
            "etapa": 2,
            "prob": tec["probabilidad_pct"],
            "fecha_corta": info.get("fecha_corta", hoy_corta),
            "p_ini": p_ini,
            "p_act": p_act,
            "var_seq": var_seq,
            "motivo": f"Escalada a 2⭐⭐ ({var_seq:+.1f}% vs base)",
        })
    elif etapa == 2 and var_seq >= -2.5 and not tec.get("vela_agotada") and tec["rsi_1h"] <= 77.0:
      etapa = 3
      if not info.get("alerta_a3"):
        info["alerta_a3"] = True
        alertas.append({
            "base": sym[:-4],
            "etapa": 3,
            "prob": tec["probabilidad_pct"],
            "fecha_corta": info.get("fecha_corta", hoy_corta),
            "p_ini": p_ini,
            "p_act": p_act,
            "var_seq": var_seq,
            "motivo": f"Escalada a 3⭐⭐⭐ ROJO ({var_seq:+.1f}% vs base)",
        })

    rep_ef = int(info.get("rep_efectiva", rep_map.get(sym[:-4], 0) + 1))
    en_conf = bool(info.get("en_confluencia", sym[:-4] in mapa_pre))
    info.update({
        "etapa": etapa,
        "estrellas": etapa,
        "precio_actual": p_act,
        "var_seq": round(var_seq, 2),
        "prob_actual": tec["probabilidad_pct"],
        "conv_hist": _conv_historica_estimada(rep_ef, etapa, en_conf),
        "tec": tec,
    })
    posta[sym] = info

  cand_ord = sorted(cand, key=lambda x: (x["es_repesca"], x["presion"]), reverse=True)[:35]
  verdes_fmt = []
  for it in cand_ord:
    sym, base = it["symbol"], it["base"]
    if sym in posta:
      continue
    tec = analizar_historia_y_tecnico(session, sym)
    if not tec["ok"] or tec.get("estructura_1d") == "Caída Libre 1d":
      continue
    rep_ef = rep_map.get(base, 0) + 1
    en_conf = base in mapa_pre
    conv_h = _conv_historica_estimada(rep_ef, 1, en_conf)
    posta[sym] = {
        "symbol": sym,
        "base": base,
        "fecha_iso": hoy_iso,
        "fecha_corta": hoy_corta,
        "precio_inicio": it["precio_f"],
        "precio_actual": it["precio_f"],
        "prob_inicio": tec["probabilidad_pct"],
        "prob_actual": tec["probabilidad_pct"],
        "conv_hist": conv_h,
        "var_seq": 0.0,
        "etapa": 1,
        "estrellas": 1,
        "rep_efectiva": rep_ef,
        "en_confluencia": en_conf,
        "motivo": f"Radar Verde ({tec['estructura_1d']}, RSI {tec['rsi_1h']})",
        "tec": tec,
        "alerta_a2": False,
        "alerta_a3": False,
    }
    menc[sym] = 2
    verdes_fmt.append({
        "symbol": sym,
        "base": base,
        "estrellas": 1,
        "probabilidad_pct": tec["probabilidad_pct"],
        "conv_hist": conv_h,
        "rep_efectiva": rep_ef,
        "en_confluencia": en_conf,
        "precio_inicio": it["precio_f"],
        "precio_f": it["precio_f"],
        "cambio_f": it["cambio_f"],
        "var_seq": 0.0,
        "fecha_corta": hoy_corta,
        "motivo_ia": f"Setup limpio en {tec['estructura_1d']} ({tec['fib_tag']})",
        "var_1h": tec["var_1h"],
        "rsi_1h": tec["rsi_1h"],
        "estructura_1d": tec["estructura_1d"],
        "fib_tag": tec["fib_tag"],
    })
    if len(verdes_fmt) >= LEYES_CONFIG["TOP_FINAL_VERDE"]:
      break

  amarillas_fmt, rojas_fmt = [], []
  for sym, d in posta.items():
    mkt = mapa.get(sym)
    if not mkt:
      continue
    tec = d.get("tec") or {}
    et = int(d.get("etapa", 1))
    rep_ef = int(d.get("rep_efectiva", 1))
    en_conf = bool(d.get("en_confluencia", False))
    item_p = {
        "symbol": sym,
        "base": sym[:-4],
        "estrellas": et,
        "probabilidad_pct": int(d.get("prob_actual", 50)),
        "conv_hist": float(d.get("conv_hist", _conv_historica_estimada(rep_ef, et, en_conf))),
        "rep_efectiva": rep_ef,
        "en_confluencia": en_conf,
        "precio_inicio": float(d.get("precio_inicio", mkt["precio_f"])),
        "precio_f": float(mkt["precio_f"]),
        "cambio_f": float(mkt["cambio_f"]),
        "var_seq": float(d.get("var_seq", 0.0)),
        "fecha_corta": d.get("fecha_corta", hoy_corta),
        "motivo_ia": d.get("motivo", ""),
        "var_1h": tec.get("var_1h", 0.0),
        "rsi_1h": tec.get("rsi_1h", 50.0),
        "estructura_1d": tec.get("estructura_1d", "1d"),
        "fib_tag": tec.get("fib_tag", ""),
    }
    if et == 2:
      amarillas_fmt.append(item_p)
    elif et == 3:
      rojas_fmt.append(item_p)

  historial["mencionadas"] = menc
  historial["posta"] = posta
  guardar_historial(historial)
  dictamen = "Ciclo Cazador Táctico activo: prioridad a recurrencia, escalada y confluencia."
  return (
      {
          "ROJO": rojas_fmt[: LEYES_CONFIG["CUPO_MAX_MODO2"]],
          "AMARILLO": amarillas_fmt[:8],
          "VERDE": verdes_fmt,
      },
      historial,
      dictamen,
      alertas,
      mapa,
  )


def actualizar_historial_completo_tactico(historial, mapa_mkt, mapa_pre, grupos):
  hist_comp = historial.setdefault("historial_completo", {})
  hoy_iso = ahora_art().strftime("%Y-%m-%d")

  for grp in ("ROJO", "AMARILLO", "VERDE"):
    for it in grupos.get(grp, []):
      sym = it["symbol"]
      key = f"{sym}_{hoy_iso}"
      p_ini = float(it.get("precio_inicio") or it.get("precio_f") or 0.0)
      p_act = float(it.get("precio_f") or p_ini)
      if p_ini <= 0:
        continue
      et_max = 3 if grp == "ROJO" else (2 if grp == "AMARILLO" else 1)
      et_lbl = (
          "3⭐⭐⭐ ROJO CERTIFICADO"
          if et_max == 3
          else ("2⭐⭐ AMARILLO" if et_max == 2 else "1⭐ VERDE")
      )
      prev = hist_comp.get(key, {})
      prev_et = int(prev.get("etapa_max", 1))
      var_act = round(((p_act - p_ini) / p_ini) * 100, 2) if p_act > 0 else 0.0
      max_g = max(float(prev.get("max_gain_pct") or 0.0), max(0.0, var_act))
      max_dd = min(float(prev.get("max_dd_pct") or 0.0), min(0.0, var_act))

      hist_comp[key] = {
          "id": key,
          "symbol": sym,
          "ticker": it.get("base", sym[:-4]),
          "fecha_deteccion": hoy_iso,
          "etapa_max": max(prev_et, et_max),
          "etiqueta_etapa": et_lbl if et_max >= prev_et else prev.get("etiqueta_etapa", et_lbl),
          "precio_inicio": p_ini,
          "precio_actual": p_act,
          "precio_max": max(float(prev.get("precio_max") or 0.0), p_ini, p_act),
          "precio_min": min(float(prev.get("precio_min") or p_ini), p_ini, p_act if p_act > 0 else p_ini),
          "max_gain_pct": max_g,
          "max_dd_pct": max_dd,
          "estructura_1d": it.get("estructura_1d", "1d"),
          "fib_tag": it.get("fib_tag", ""),
          "rsi_1h": float(it.get("rsi_1h") or 50.0),
          "en_confluencia": bool(it.get("en_confluencia") or (it.get("base", "") in mapa_pre)),
          "resultado_real": "REBOTE_EXITOSO (>=+8%)" if max_g >= 8.0 else "EN_MADURACION (<=3d)",
          "origen_dato": "Bot Cazador Táctico",
          "motivo": it.get("motivo_ia") or "",
      }

  guardar_historial(historial)
  return hist_comp


def ejecutar_asistente_ia_tactico(hist_comp, grupos):
  regs = list(hist_comp.values())
  total = len(regs)
  exitosos = [r for r in regs if float(r.get("max_gain_pct") or 0.0) >= 6.0]
  tasa_exito = round((len(exitosos) / total) * 100, 1) if total > 0 else 0.0
  activas = []
  for grp in ("ROJO", "AMARILLO", "VERDE"):
    for it in grupos.get(grp, []):
      activas.append({
          "ticker": it.get("base", ""),
          "etapa_actual": grp,
          "estrellas": int(it.get("estrellas", 1)),
          "blindaje_pct": int(it.get("probabilidad_pct", 50)),
          "precio_inicio": float(it.get("precio_inicio") or 0.0),
          "precio_actual": float(it.get("precio_f") or 0.0),
          "var_seq_pct": float(it.get("var_seq") or 0.0),
          "estructura_1d": it.get("estructura_1d", ""),
          "fib_tag": it.get("fib_tag", ""),
          "stop_sugerido_pct": -5.0,
          "accion_matriz": grp,
          "dictamen_ia": it.get("motivo_ia", ""),
      })
  return {
      "total_senales_historicas": total,
      "tasa_exito_6pct": tasa_exito,
      "stop_optimo_sugerido_pct": -5.0,
      "senales_activas_evaluadas": activas,
  }


# ==============================================================================
# EXCEL MAESTRO COMPLETO (7 PESTAÑAS CON FÓRMULAS, ESTILOS Y AUDITORÍA)
# ==============================================================================
def _crear_libro_base_desde_cero():
  wb = openpyxl.Workbook()
  ws1 = wb.active
  ws1.title = "1_RESUMEN_MENSUAL_IA"
  ws2 = wb.create_sheet("2_RADAR_ACTIVO_IA")
  ws3 = wb.create_sheet("3_REGISTRO_MAESTRO")
  ws4 = wb.create_sheet("4_RANKING_MONEDAS")
  ws5 = wb.create_sheet("5_AUDITORIA_SETUPS")
  ws6 = wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")
  ws7 = wb.create_sheet("7_AUDITORIA_ESCAPADAS")

  HDR_FILL = PatternFill("solid", fgColor="1E293B")
  SUB_FILL = PatternFill("solid", fgColor="334155")
  ZEBRA_FILL = PatternFill("solid", fgColor="F8FAFC")
  FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="0F172A")
  FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
  FONT_BODY = Font(name="Calibri", size=10, bold=False, color="1E293B")
  FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="0F172A")
  THIN = Side(style="thin", color="CBD5E1")
  BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

  for ws, titulo in [
      (ws1, "RESUMEN MENSUAL IA — CAZADOR TÁCTICO"),
      (ws2, "RADAR ACTIVO IA — SEÑALES EN SEGUIMIENTO"),
      (ws3, "REGISTRO MAESTRO — HISTORIAL DE DETECCIONES"),
      (ws4, "RANKING DE MONEDAS — RECURRENCIA Y DESEMPEÑO"),
      (ws5, "AUDITORÍA DE SETUPS — ESTRUCTURA 1D, FIBONACCI Y RSI"),
      (ws6, "FILTRO POTENCIAL VERDE — PRE-SELECCIÓN RADAR"),
      (ws7, "AUDITORÍA DE ESCAPADAS — CONFLUENCIA Y REBOTES"),
  ]:
    ws["A1"] = titulo
    ws["A1"].font = FONT_TITLE
    ws["A2"] = f"Actualizado: {ahora_art().strftime('%Y-%m-%d %H:%M ART')}"
    ws["A2"].font = Font(name="Calibri", size=9, italic=True, color="475569")
    ws.freeze_panes = "A5"

  ws1["A4"] = "PERÍODO (AAAA-MM)"
  ws1["A4"].font = FONT_BOLD
  ws1["B4"] = ahora_art().strftime("%Y-%m")
  ws1["B4"].font = FONT_BOLD
  ws1["B4"].border = BORDER

  for ci, ht in enumerate(["MÉTRICA", "VALOR", "DETALLE"], 1):
    c = ws1.cell(6, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER
    c.alignment = Alignment(horizontal="center" if ci == 2 else "left", vertical="center")

  kpis1 = [
      ("Señales Totales del Mes", '=COUNTIF(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4)', "Detecciones registradas en el período"),
      ("Señales en Roja", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"ROJA")', "Señales graduadas a etapa ROJA (3⭐⭐⭐)"),
      ("Señales en Amarillo", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"AMARILLA")', "Señales en escalada AMARILLA (2⭐⭐)"),
      ("Señales en Verde", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$G$5:$G$5000,"VERDE")', "Detecciones iniciales VERDE (1⭐)"),
      ("Confluencia / Paso Pre-Exp", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$W$5:$W$5000,"SÍ*")', "Confluencia con ganadoras o graduadas"),
      ("Rebotes Exitosos (>= +8%)", '=COUNTIFS(\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4,\'3_REGISTRO_MAESTRO\'!$N$5:$N$5000,">=0.08")', "Máxima ganancia registrada >= +8%"),
      ("Ganancia Máxima Promedio", '=IFERROR(AVERAGEIFS(\'3_REGISTRO_MAESTRO\'!$N$5:$N$5000,\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4),0)', "Promedio de Máx Ganancia % del período"),
      ("Drawdown Máximo Promedio", '=IFERROR(AVERAGEIFS(\'3_REGISTRO_MAESTRO\'!$O$5:$O$5000,\'3_REGISTRO_MAESTRO\'!$C$5:$C$5000,B4),0)', "Promedio de Máx DD % del período"),
  ]
  for idx, (m, f_val, det) in enumerate(kpis1, 7):
    fill = ZEBRA_FILL if idx % 2 == 1 else PatternFill(fill_type=None)
    c1 = ws1.cell(idx, 1, m)
    c2 = ws1.cell(idx, 2, f_val)
    c3 = ws1.cell(idx, 3, det)
    for c in (c1, c2, c3):
      c.font = FONT_BODY
      c.border = BORDER
      if fill.fill_type:
        c.fill = fill
    if "Promedio" in m:
      c2.number_format = "+0.00%;-0.00%;0.00%"
    else:
      c2.number_format = "#,##0"
    c2.alignment = Alignment(horizontal="right", vertical="center")

  hdrs2 = [
      "MONEDA", "ETAPA ACTUAL", "BLINDAJE IA", "PRECIO INICIO",
      "PRECIO ACTUAL", "VAR %", "ESTRUCTURA 1D", "FIBONACCI 4H",
      "STOP ÓPTIMO", "ACCIÓN", "DICTAMEN IA",
  ]
  for ci, ht in enumerate(hdrs2, 1):
    c = ws2.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")

  hdrs3 = [
      "ID", "Fecha", "Período (AAAA-MM)", "Nombre Mes", "Hora", "Moneda",
      "Catalogación", "Etapa / Blindaje", "Precio Inicio", "Precio Actual",
      "Var %", "Precio Máx", "Precio Mín", "Máx Ganancia %", "Máx DD %",
      "Ret 24h %", "Ret 48h %", "Ret 72h %", "Estructura 1D",
      "Fibonacci 4H", "RSI 1H", "Resultado Real", "Paso Pre-Exp",
      "Operada Trader", "Origen Dato", "Motivo / Dictamen IA",
  ]
  for ci, ht in enumerate(hdrs3, 1):
    c = ws3.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")

  hdrs4 = [
      "MONEDA", "APARICIONES", "ETAPA MÁXIMA", "MÁX GANANCIA %",
      "MÁX DD %", "CONFLUENCIA", "ESTADO",
  ]
  for ci, ht in enumerate(hdrs4, 1):
    c = ws4.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = SUB_FILL
    c.border = BORDER

  hdrs5 = [
      "MONEDA", "FECHA", "ETAPA", "ESTRUCTURA 1D", "FIBONACCI 4H",
      "RSI 1H", "MÁX GANANCIA %", "DICTAMEN / MOTIVO",
  ]
  for ci, ht in enumerate(hdrs5, 1):
    c = ws5.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = SUB_FILL
    c.border = BORDER

  hdrs6 = [
      "MONEDA", "BLINDAJE IA", "PRECIO ACTUAL", "VAR 24H %",
      "ESTRUCTURA 1D", "FIBONACCI 4H", "MOTIVO IA",
  ]
  for ci, ht in enumerate(hdrs6, 1):
    c = ws6.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = SUB_FILL
    c.border = BORDER

  hdrs7 = [
      "MONEDA", "FECHA", "PRECIO INICIO", "PRECIO MÁX",
      "MÁX GANANCIA %", "CONFLUENCIA", "RESULTADO REAL",
  ]
  for ci, ht in enumerate(hdrs7, 1):
    c = ws7.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = SUB_FILL
    c.border = BORDER

  return wb


def actualizar_excel_tactico(hist_comp, grupos, reporte_ia):
  wb = _crear_libro_base_desde_cero()
  ws2 = wb["2_RADAR_ACTIVO_IA"]
  ws3 = wb["3_REGISTRO_MAESTRO"]
  ws4 = wb["4_RANKING_MONEDAS"]
  ws5 = wb["5_AUDITORIA_SETUPS"]
  ws6 = wb["6_FILTRO_POTENCIAL_VERDE"]
  ws7 = wb["7_AUDITORIA_ESCAPADAS"]

  THIN = Side(style="thin", color="CBD5E1")
  BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
  FONT_BODY = Font(name="Calibri", size=10, bold=False, color="1E293B")
  ZEBRA_FILL = PatternFill("solid", fgColor="F8FAFC")

  for idx, a in enumerate(reporte_ia.get("senales_activas_evaluadas") or [], 5):
    fill = ZEBRA_FILL if idx % 2 == 1 else PatternFill(fill_type=None)
    vals2 = [
        a.get("ticker", ""),
        a.get("etapa_actual", ""),
        f"{a.get('blindaje_pct', 0)}%",
        float(a.get("precio_inicio") or 0.0),
        float(a.get("precio_actual") or 0.0),
        float(a.get("var_seq_pct") or 0.0) / 100.0,
        a.get("estructura_1d", ""),
        a.get("fib_tag", ""),
        f"{a.get('stop_sugerido_pct', -5.0)}%",
        a.get("accion_matriz", ""),
        a.get("dictamen_ia", ""),
    ]
    for ci, v in enumerate(vals2, 1):
      c = ws2.cell(idx, ci, v)
      c.font = FONT_BODY
      c.border = BORDER
      if fill.fill_type:
        c.fill = fill
      if ci in (4, 5):
        c.number_format = "$#,##0.000000"
      elif ci == 6:
        c.number_format = "+0.00%;-0.00%;0.00%"

  hora_now = ahora_art().strftime("%H:%M")
  regs_ord = sorted(
      hist_comp.values(),
      key=lambda r: (str(r.get("fecha_deteccion", "")), int(r.get("etapa_max", 1))),
      reverse=True,
  )
  for idx, r in enumerate(regs_ord, 5):
    fill = ZEBRA_FILL if idx % 2 == 1 else PatternFill(fill_type=None)
    f_str = str(r.get("fecha_deteccion") or ahora_art().strftime("%Y-%m-%d"))[:10]
    f_dt = _parsear_fecha_excel(f_str)
    moneda = str(r.get("ticker") or r.get("symbol", "")[:-4]).upper()
    et_max = int(r.get("etapa_max", 1))
    cat = "ROJA" if et_max == 3 else ("AMARILLA" if et_max == 2 else "VERDE")
    p_ini = float(r.get("precio_inicio") or 0.0)
    p_act = float(r.get("precio_actual") or p_ini)
    var_pct = ((p_act - p_ini) / p_ini) if p_ini > 0 else 0.0
    vals3 = [
        r.get("id", f"{moneda}USDT_{f_str}"),
        f_str,
        f_dt.strftime("%Y-%m"),
        MESES_ES.get(f_dt.month, ""),
        hora_now,
        moneda,
        cat,
        r.get("etiqueta_etapa", "1⭐ VERDE"),
        p_ini,
        p_act,
        var_pct,
        float(r.get("precio_max") or max(p_ini, p_act)),
        float(r.get("precio_min") or min(p_ini, p_act)),
        float(r.get("max_gain_pct") or 0.0) / 100.0,
        float(r.get("max_dd_pct") or 0.0) / 100.0,
        None,
        None,
        None,
        r.get("estructura_1d", "1d"),
        r.get("fib_tag", ""),
        float(r.get("rsi_1h") or 50.0),
        r.get("resultado_real", "EN_MADURACION (<=3d)"),
        "SÍ (Confluencia)" if r.get("en_confluencia") else ("SÍ (Graduada)" if et_max == 3 else "NO"),
        "NO",
        r.get("origen_dato", "Bot Cazador Táctico"),
        r.get("motivo", ""),
    ]
    for ci, v in enumerate(vals3, 1):
      c = ws3.cell(idx, ci, v)
      c.font = FONT_BODY
      c.border = BORDER
      if fill.fill_type:
        c.fill = fill
      if ci in (9, 10, 12, 13):
        c.number_format = "$#,##0.000000"
      elif ci in (11, 14, 15) and v is not None:
        c.number_format = "+0.00%;-0.00%;0.00%"

  # Hoja 4: Ranking por moneda
  por_moneda = {}
  for r in regs_ord:
    tk = str(r.get("ticker") or r.get("symbol", "")[:-4]).upper()
    if not tk:
      continue
    entry = por_moneda.setdefault(
        tk,
        {
            "apariciones": 0,
            "etapa_max": 1,
            "max_g": 0.0,
            "max_dd": 0.0,
            "confluencia": False,
        },
    )
    entry["apariciones"] += 1
    entry["etapa_max"] = max(entry["etapa_max"], int(r.get("etapa_max", 1)))
    entry["max_g"] = max(entry["max_g"], float(r.get("max_gain_pct") or 0.0))
    entry["max_dd"] = min(entry["max_dd"], float(r.get("max_dd_pct") or 0.0))
    entry["confluencia"] = entry["confluencia"] or bool(r.get("en_confluencia"))

  rank_ord = sorted(
      por_moneda.items(),
      key=lambda kv: (kv[1]["apariciones"], kv[1]["etapa_max"], kv[1]["max_g"]),
      reverse=True,
  )
  for idx, (tk, st) in enumerate(rank_ord, 5):
    fill = ZEBRA_FILL if idx % 2 == 1 else PatternFill(fill_type=None)
    vals4 = [
        tk,
        st["apariciones"],
        f"Etapa {st['etapa_max']}",
        st["max_g"] / 100.0,
        st["max_dd"] / 100.0,
        "SÍ" if st["confluencia"] else "NO",
        "RECURRENTE" if st["apariciones"] >= 3 else "SEGUIMIENTO",
    ]
    for ci, v in enumerate(vals4, 1):
      c = ws4.cell(idx, ci, v)
      c.font = FONT_BODY
      c.border = BORDER
      if fill.fill_type:
        c.fill = fill
      if ci in (4, 5):
        c.number_format = "+0.00%;-0.00%;0.00%"

  # Hoja 5: Auditoría de setups
  for idx, r in enumerate(regs_ord[:120], 5):
    fill = ZEBRA_FILL if idx % 2 == 1 else PatternFill(fill_type=None)
    et_m = int(r.get("etapa_max", 1))
    vals5 = [
        str(r.get("ticker") or ""),
        str(r.get("fecha_deteccion") or "")[:10],
        "ROJA" if et_m == 3 else ("AMARILLA" if et_m == 2 else "VERDE"),
        str(r.get("estructura_1d") or ""),
        str(r.get("fib_tag") or ""),
        float(r.get("rsi_1h") or 50.0),
        float(r.get("max_gain_pct") or 0.0) / 100.0,
        str(r.get("motivo") or ""),
    ]
    for ci, v in enumerate(vals5, 1):
      c = ws5.cell(idx, ci, v)
      c.font = FONT_BODY
      c.border = BORDER
      if fill.fill_type:
        c.fill = fill
      if ci == 7:
        c.number_format = "+0.00%;-0.00%;0.00%"

  # Hoja 6: Filtro potencial verde (empieza en fila 5 bajo cabecera en fila 4)
  for idx, it_v in enumerate(grupos.get("VERDE", []), 5):
    fill = ZEBRA_FILL if idx % 2 == 1 else PatternFill(fill_type=None)
    vals6 = [
        it_v.get("base", ""),
        int(it_v.get("probabilidad_pct", 0)) / 100.0,
        float(it_v.get("precio_f") or 0.0),
        float(it_v.get("cambio_f") or 0.0) / 100.0,
        it_v.get("estructura_1d", ""),
        it_v.get("fib_tag", ""),
        it_v.get("motivo_ia", ""),
    ]
    for ci, v in enumerate(vals6, 1):
      c = ws6.cell(idx, ci, v)
      c.font = FONT_BODY
      c.border = BORDER
      if fill.fill_type:
        c.fill = fill
      if ci == 2:
        c.number_format = "0%"
      elif ci == 3:
        c.number_format = "$#,##0.000000"
      elif ci == 4:
        c.number_format = "+0.00%;-0.00%;0.00%"

  # Hoja 7: Auditoría de escapadas / confluencias
  escapadas = [
      r for r in regs_ord
      if bool(r.get("en_confluencia")) or float(r.get("max_gain_pct") or 0.0) >= 8.0
  ]
  for idx, r in enumerate(escapadas[:100], 5):
    fill = ZEBRA_FILL if idx % 2 == 1 else PatternFill(fill_type=None)
    vals7 = [
        str(r.get("ticker") or ""),
        str(r.get("fecha_deteccion") or "")[:10],
        float(r.get("precio_inicio") or 0.0),
        float(r.get("precio_max") or r.get("precio_inicio") or 0.0),
        float(r.get("max_gain_pct") or 0.0) / 100.0,
        "SÍ" if r.get("en_confluencia") else "NO",
        str(r.get("resultado_real") or ""),
    ]
    for ci, v in enumerate(vals7, 1):
      c = ws7.cell(idx, ci, v)
      c.font = FONT_BODY
      c.border = BORDER
      if fill.fill_type:
        c.fill = fill
      if ci in (3, 4):
        c.number_format = "$#,##0.000000"
      elif ci == 5:
        c.number_format = "+0.00%;-0.00%;0.00%"

  for ws in wb.worksheets:
    for col in ws.columns:
      col_letter = get_column_letter(col[0].column)
      max_len = max(
          (len(str(c.value or "")) for c in col if not str(c.value or "").startswith("=")),
          default=10,
      )
      ws.column_dimensions[col_letter].width = min(46, max(12, max_len + 3))

  wb.save(EXCEL_TACTICO_FILE)
  print(f"✅ Excel completo guardado sin errores: {EXCEL_TACTICO_FILE}")


# ==============================================================================
# ENVÍO A TELEGRAM (FORMATO EXTENDIDO Y DETALLADO)
# ==============================================================================
def _tg_post(endpoint, data=None, files=None):
  if not TELEGRAM_BOT_TOKEN:
    print("❌ TELEGRAM_BOT_TOKEN vacío: omitiendo envío a Telegram.")
    return False
  url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/{endpoint}"
  payload = dict(data or {})
  payload["chat_id"] = TELEGRAM_CHAT_ID
  if TELEGRAM_TOPIC_ID and str(TELEGRAM_TOPIC_ID).isdigit() and int(TELEGRAM_TOPIC_ID) > 1:
    payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
  try:
    r = requests.post(url, data=payload, files=files, timeout=25)
    if r.status_code == 200 and r.json().get("ok"):
      print(f"📨 Telegram OK ({endpoint})")
      return True
    print(f"⚠️ Telegram error {endpoint} [{r.status_code}]: {r.text[:200]}")
  except Exception as e:
    print(f"⚠️ Excepción Telegram {endpoint}: {e}")
  return False


def _formatear_bloque_moneda(it, emoji_etapa, etiqueta_etapa):
  base = html.escape(str(it.get("base", "")))
  estrellas = int(it.get("estrellas", 1))
  stars_txt = "⭐" * max(1, min(3, estrellas))
  blindaje = int(it.get("probabilidad_pct", 50))
  conv_hist = float(it.get("conv_hist", 43.2))
  rep_ef = int(it.get("rep_efectiva", 1))
  en_conf = bool(it.get("en_confluencia", False))
  conf_tag = " | 🔥 <b>CONFLUENCIA</b>" if en_conf else ""
  f_ini = html.escape(str(it.get("fecha_corta") or ahora_art().strftime("%d/%m")))
  p_ini = formatear_precio(it.get("precio_inicio") or it.get("precio_f"))
  p_act = formatear_precio(it.get("precio_f"))
  v_seq = float(it.get("var_seq", 0.0))
  est_1d = html.escape(str(it.get("estructura_1d", "1d")))
  fib_t = html.escape(str(it.get("fib_tag", "Fib N/D")))
  v_1h = float(it.get("var_1h", 0.0))
  rsi_1h = float(it.get("rsi_1h", 50.0))
  motivo = html.escape(str(it.get("motivo_ia", "")))
  url_web = f"{BASE_URL_NETLIFY}/?coin={base}"

  return (
      f"{emoji_etapa} <b>{base}</b> {stars_txt} [{etiqueta_etapa}] "
      f"[Blindaje: <b>{blindaje}%</b> | Conv.Hist: <b>{conv_hist:.1f}%</b> | Rep: <b>{rep_ef}</b>{conf_tag}]\n"
      f"   • Inicio ({f_ini}): {p_ini} ➔ Actual: <b>{p_act}</b> (<b>{v_seq:+.2f}%</b>)\n"
      f"   • {est_1d} | {fib_t} | 1h: <b>{v_1h:+.2f}%</b> | RSI: <b>{rsi_1h:.1f}</b>\n"
      f"   • 💡 <i>{motivo}</i>\n"
      f"   • <a href=\"{url_web}\">Ver Panel Web</a>"
  )


def enviar_reporte_telegram_tactico(grupos, dictamen, alertas, reporte_ia, historial):
  ts_art = ahora_art().strftime("%Y-%m-%d %H:%M ART")
  for al in alertas:
    msg_al = (
        f"🚨 <b>ESCALADA • {html.escape(al['base'])} (Etapa {al['etapa']})</b>\n"
        f"Inicio ({html.escape(al['fecha_corta'])}): {formatear_precio(al['p_ini'])} "
        f"➔ Actual: <b>{formatear_precio(al['p_act'])}</b> (<b>{al['var_seq']:+.2f}%</b>)\n"
        f"💡 {html.escape(str(al.get('motivo', '')))}"
    )
    _tg_post("sendMessage", {"text": msg_al, "parse_mode": "HTML", "disable_web_page_preview": True})

  cabecera = (
      f"🔥 <b>CAZADOR TÁCTICO • 6 LEYES IA</b>\n"
      f"🗓 <code>{ts_art}</code>\n"
      f"📊 Activas: 🔴 Rojo: <b>{len(grupos['ROJO'])}</b> | "
      f"🟡 Amarillo: <b>{len(grupos['AMARILLO'])}</b> | "
      f"🟢 Verde: <b>{len(grupos['VERDE'])}</b>\n"
      f"🧠 <i>{html.escape(dictamen)}</i>\n"
      f"📈 Histórico: <b>{reporte_ia.get('total_senales_historicas', 0)}</b> señales | "
      f"Tasa +6%: <b>{reporte_ia.get('tasa_exito_6pct', 0.0):.1f}%</b>"
  )

  secciones = [cabecera]
  for titulo, items, em, et_lbl in [
      ("🔴 ROJO (3⭐⭐⭐ CERTIFICADO)", grupos.get("ROJO", []), "🔴", "ROJO_CERTIFICADO"),
      ("🟡 AMARILLO (2⭐⭐ ESCALANDO)", grupos.get("AMARILLO", []), "🟡", "AMARILLO_ESCALADA"),
      ("🟢 VERDE TOP (1⭐ RADAR)", grupos.get("VERDE", []), "🟢", "VERDE_RADAR"),
  ]:
    if items:
      bloque = [f"\n<b>{titulo}</b>"]
      for it in items[:5]:
        bloque.append(_formatear_bloque_moneda(it, em, et_lbl))
      secciones.append("\n".join(bloque))

  # Enviar en mensajes separados si supera el límite de Telegram para que nunca se corte a la mitad
  mensaje_actual = ""
  for sec in secciones:
    candidato = f"{mensaje_actual}\n{sec}".strip() if mensaje_actual else sec
    if len(candidato) > 3950:
      if mensaje_actual:
        _tg_post("sendMessage", {"text": mensaje_actual, "parse_mode": "HTML", "disable_web_page_preview": True})
      mensaje_actual = sec[:3950]
    else:
      mensaje_actual = candidato
  if mensaje_actual:
    _tg_post("sendMessage", {"text": mensaje_actual, "parse_mode": "HTML", "disable_web_page_preview": True})

  if os.path.exists(EXCEL_TACTICO_FILE):
    with open(EXCEL_TACTICO_FILE, "rb") as f_xls:
      if _tg_post(
          "sendDocument",
          {
              "caption": (
                  f"📊 <b>Excel Histórico Cazador Táctico</b> ({ahora_art().strftime('%Y-%m-%d')})\n"
                  f"Señales auditadas: <b>{reporte_ia.get('total_senales_historicas', 0)}</b> | "
                  f"Tasa +6%: <b>{reporte_ia.get('tasa_exito_6pct', 0.0):.1f}%</b>"
              ),
              "parse_mode": "HTML",
          },
          files={"document": f_xls},
      ):
        historial["ultimo_envio_excel"] = ahora_art().strftime("%Y-%m-%d %H:%M")
        guardar_historial(historial)


def main():
  t0 = time.time()
  print(f"🚀 Iniciando Cazador Táctico IA ({ahora_art().strftime('%Y-%m-%d %H:%M:%S ART')})...")
  session = crear_sesion_binance()
  activos, tickers = obtener_datos_binance(session)
  print(f"📡 Binance Spot: {len(activos)} pares USDT | {len(tickers)} tickers")
  if not activos or not tickers:
    print("❌ Sin datos válidos de Binance.")
    sys.exit(1)

  mapa_pre = cargar_mapa_pre_explosion()
  historial = cargar_historial()
  grupos, historial, dictamen, alertas, mapa_mkt = ejecutar_posta_colores(
      session, tickers, activos, historial, mapa_pre
  )
  hist_comp = actualizar_historial_completo_tactico(
      historial, mapa_mkt, mapa_pre, grupos
  )
  reporte_ia = ejecutar_asistente_ia_tactico(hist_comp, grupos)
  actualizar_excel_tactico(hist_comp, grupos, reporte_ia)
  enviar_reporte_telegram_tactico(grupos, dictamen, alertas, reporte_ia, historial)
  print(f"✅ Finalizado en {time.time() - t0:.1f}s")


if __name__ == "__main__":
  main()
