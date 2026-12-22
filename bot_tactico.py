import gc
import glob
import hashlib
import html
import json
import os
import re
import socket
import subprocess
import sys
import time
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime, timedelta, timezone

socket.setdefaulttimeout(6.0)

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

import matplotlib
import openpyxl
import requests
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

matplotlib.use("Agg")

# ==============================================================================
# CONFIGURACIÓN GLOBAL Y VARIABLES DE ENTORNO
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))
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

BASE_URL_NETLIFY = "https://gregarious-frangollo-0346c5.netlify.app"
HISTORIAL_FILE = "historial_perlas.json"
HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
EXCEL_TACTICO_FILE = (
    os.getenv("EXCEL_TACTICO_FILE") or "HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx"
).strip()
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"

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
    "TOP_FINAL_VERDE": 5,
    "CUPO_MAX_MODO2": 9,
    "STOP_OPTIMO_PCT": -7.5,
}

# Lista maestra única de sintéticos/acciones *B (sincronizada con los 4 bots)
EXCLUDED_SYNTHETIC_B = {
    "SOXLB", "SOXSB", "AXTIB", "BABAB", "BMNRB", "BNCB", "BOTB", "BRKBB",
    "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB", "CRWVB", "CYPHB",
    "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB", "GLWB", "HOODB",
    "HPEB", "IBMB", "INTCB", "INTWB", "IRENB", "KORUB", "LITEB", "LLYB",
    "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB", "MUUB", "MVLLB", "NBISB",
    "NVDAB", "POPMARTB", "SKDDB", "SKHYB", "SNDKB", "SNXXB", "AVGOB", "BEB",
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

DIAS_SEMANA_ES = {
    0: "Lunes", 1: "Martes", 2: "Miércoles", 3: "Jueves",
    4: "Viernes", 5: "Sábado", 6: "Domingo",
}

BINANCE_ENDPOINTS = [
    "https://data-api.binance.vision",
    "https://api.binance.com",
]


def ahora_art():
  return datetime.now(TZ_ART)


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


def _etapa_con_estrellas(etapa_raw):
  s = str(etapa_raw or "").strip().upper()
  if "ROJ" in s or "3" in s:
    return "ROJO", "ROJO (3⭐⭐⭐)", 3
  if "AMARILL" in s or "2" in s:
    return "AMARILLO", "AMARILLO (2⭐⭐)", 2
  return "VERDE", "VERDE (1⭐)", 1


def _ventana_tiempo_similitud(etapa_num, estructura_1d=""):
  est = str(estructura_1d or "")
  if etapa_num >= 3:
    return "2-4 días"
  if etapa_num == 2:
    return "3-7 días"
  if "Suelo" in est:
    return "5-15 días"
  return "4-10 días"


def es_ticker_excluido_spot(base):
  b = (base or "").strip().upper()
  if not b or not re.match(r"^[A-Z0-9]+$", b):
    return True
  return b in EXCLUDED_SYNTHETIC_B or b in EXCL_RADAR


def es_token_accion_o_estancado(base, precio_f, cambio_f, vol_f, es_confluencia):
  b = (base or "").strip().upper()
  if b in EXCLUDED_SYNTHETIC_B:
    return True
  if re.match(r"^[A-Z]{2,6}[BX]$", b) and precio_f >= 20.0:
    return True
  if not es_confluencia and precio_f >= 25.0:
    return True
  if not es_confluencia and abs(cambio_f) < 0.05 and vol_f < 2_500_000:
    return True
  return False


# ==============================================================================
# CONEXIÓN BINANCE Y ANÁLISIS TÉCNICO (OPTIMIZADO PARA GITHUB ACTIONS)
# ==============================================================================
def obtener_datos_binance():
  activos, tickers = set(), []
  headers = {"User-Agent": "Mozilla/5.0", "Accept": "application/json"}
  for base in BINANCE_ENDPOINTS:
    try:
      r = requests.get(f"{base}/api/v3/exchangeInfo", headers=headers, timeout=(3, 6))
      if r.status_code == 200:
        for s in r.json().get("symbols", []):
          if (
              s.get("status") == "TRADING"
              and s.get("isSpotTradingAllowed", True)
              and s.get("quoteAsset") == "USDT"
          ):
            activos.add(s["symbol"])
        if activos:
          break
    except Exception:
      continue

  for base in BINANCE_ENDPOINTS:
    try:
      r = requests.get(f"{base}/api/v3/ticker/24hr", headers=headers, timeout=(3, 8))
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


def analizar_historia_y_tecnico(symbol):
  """Usa 2 consultas (1d + 1h) sobre data-api.binance.vision para máxima rapidez."""
  headers = {"User-Agent": "Mozilla/5.0", "Accept": "application/json"}
  for base_url in BINANCE_ENDPOINTS:
    try:
      r1d = requests.get(
          f"{base_url}/api/v3/klines",
          params={"symbol": symbol, "interval": "1d", "limit": 60},
          headers=headers,
          timeout=(2.5, 4.0),
      )
      if r1d.status_code != 200:
        continue
      r1h = requests.get(
          f"{base_url}/api/v3/klines",
          params={"symbol": symbol, "interval": "1h", "limit": 48},
          headers=headers,
          timeout=(2.5, 4.0),
      )
      if r1h.status_code != 200:
        continue

      k1d, k1h = r1d.json(), r1h.json()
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

      hi4 = max(float(x[2]) for x in k1h)
      lo4 = min(float(x[3]) for x in k1h)
      rng4 = hi4 - lo4
      fib_tag = "Fib N/D"
      fib_sano = True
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
      var_1h = round(((cl1h - o1h) / o1h) * 100, 2) if o1h > 0 else 0.0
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
      prob += 10 if var_1h > 0.0 else (5 if var_1h >= -1.0 else 1)
      if not fib_sano:
        prob -= 6
      if estructura_1d == "Caída Libre 1d":
        prob -= 25

      return {
          "ok": True,
          "probabilidad_pct": min(98, max(15, int(round(prob)))),
          "var_1h": var_1h,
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


def analizar_lote_paralelo(simbolos, max_workers=8):
  resultados = {}
  unicos = list(dict.fromkeys(simbolos))[:35]
  if not unicos:
    return resultados
  ex = ThreadPoolExecutor(max_workers=max_workers)
  fut_map = {ex.submit(analizar_historia_y_tecnico, sym): sym for sym in unicos}
  try:
    for fut in as_completed(fut_map, timeout=20):
      sym = fut_map[fut]
      try:
        resultados[sym] = fut.result(timeout=0.5)
      except Exception:
        resultados[sym] = {"ok": False, "probabilidad_pct": 0}
  except Exception:
    pass
  finally:
    ex.shutdown(wait=False, cancel_futures=True)
  return resultados


# ==============================================================================
# MEMORIA, CONFLUENCIA Y RECURRENCIA DESDE EXCEL V6 (LECTURA COMPLETA)
# ==============================================================================
def cargar_contexto_excel_v6():
  rep_excel = Counter()
  mapa_v6_conf = {}
  if not os.path.exists(EXCEL_TACTICO_FILE):
    return rep_excel, mapa_v6_conf
  try:
    wb = openpyxl.load_workbook(EXCEL_TACTICO_FILE, read_only=True, data_only=True)
    if "3_REGISTRO_MAESTRO" in wb.sheetnames:
      ws3 = wb["3_REGISTRO_MAESTRO"]
      for row in ws3.iter_rows(min_row=5, max_row=ws3.max_row, min_col=6, max_col=6, values_only=True):
        mon = str(row[0] or "").strip().upper()
        if mon and not es_ticker_excluido_spot(mon):
          rep_excel[mon] += 1

    if "7_SEGUIMIENTO_GRADUADAS_30D" in wb.sheetnames:
      ws7 = wb["7_SEGUIMIENTO_GRADUADAS_30D"]
      for row in ws7.iter_rows(min_row=5, max_row=ws7.max_row, min_col=2, max_col=11, values_only=True):
        mon = str(row[0] or "").strip().upper()
        if mon and not es_ticker_excluido_spot(mon):
          mapa_v6_conf[mon] = {
              "en_pre_explosion": True,
              "ganadora_30d": True,
              "fecha_verde": str(row[1] or "")[:10],
              "subida_real_pct": round(float(row[9] or 0.0) * 100.0, 2) if isinstance(row[9], (int, float)) else 0.0,
          }

    if "11_BITACORA_GANADORAS_VIVO" in wb.sheetnames:
      ws11 = wb["11_BITACORA_GANADORAS_VIVO"]
      for row in ws11.iter_rows(min_row=14, max_row=ws11.max_row, min_col=2, max_col=7, values_only=True):
        mon = str(row[1] or "").strip().upper()
        tipo = str(row[2] or "SPOT_PURO").strip().upper()
        if mon and tipo == "SPOT_PURO" and not es_ticker_excluido_spot(mon):
          sub = round(float(row[5] or 0.0) * 100.0, 2) if isinstance(row[5], (int, float)) else 0.0
          prev = mapa_v6_conf.get(mon, {})
          mapa_v6_conf[mon] = {
              "en_pre_explosion": True,
              "ganadora_30d": True,
              "fecha_verde": prev.get("fecha_verde") or str(row[0] or "")[:10],
              "subida_real_pct": max(float(prev.get("subida_real_pct") or 0.0), sub),
          }
    wb.close()
    del wb
    gc.collect()
  except Exception as e:
    print(f"⚠️ Aviso leyendo contexto histórico V6: {e}")
  return rep_excel, mapa_v6_conf


def cargar_mapa_pre_explosion(mapa_v6_conf=None):
  mapa_pre = dict(mapa_v6_conf or {})
  if os.path.exists(HISTORIAL_GANADORAS_FILE):
    try:
      with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
        dg = json.load(f)
      if isinstance(dg, dict):
        for sym, info in (dg.get("registro_verdes") or {}).items():
          tk = str(info.get("ticker") or (sym[:-4] if sym.endswith("USDT") else sym)).strip().upper()
          if tk and not re.match(r"^\d+(\.\d+)?$", tk) and tk not in EXCLUDED_SYNTHETIC_B:
            mapa_pre[tk] = {
                "en_pre_explosion": True,
                "ganadora_30d": True,
                "fecha_verde": str(info.get("fecha_verde") or "")[:10],
                "subida_real_pct": float(info.get("subida_real_pct") or 0.0),
            }
    except Exception as e:
      print(f"⚠️ Error leyendo {HISTORIAL_GANADORAS_FILE}: {e}")
  return mapa_pre


def _guardar_json_atomico(ruta, data):
  tmp = f"{ruta}.tmp"
  try:
    with open(tmp, "w", encoding="utf-8") as f:
      json.dump(data, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ruta)
    return True
  except Exception as e:
    print(f"⚠️ Error guardando {ruta}: {e}")
    if os.path.exists(tmp):
      try:
        os.remove(tmp)
      except Exception:
        pass
    return False


def cargar_historial():
  hoy = ahora_art().strftime("%Y-%m-%d")
  base = {
      "fecha": hoy,
      "mencionadas": {},
      "resumen_dia": [],
      "ultimo_envio_excel": "",
      "ultimo_excel_sha256": "",
      "posta": {},
      "graduadas_pre_explosion": {},
      "historial_completo": {},
  }
  if os.path.exists(HISTORIAL_FILE):
    try:
      with open(HISTORIAL_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)
      base["ultimo_envio_excel"] = data.get("ultimo_envio_excel", "")
      base["ultimo_excel_sha256"] = data.get("ultimo_excel_sha256", "")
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
  _guardar_json_atomico(HISTORIAL_FILE, historial)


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


def ejecutar_posta_colores(tickers, activos, historial, mapa_pre, rep_excel=None, t0=0.0):
  menc = historial.get("mencionadas", {})
  for sym in list(menc.keys()):
    menc[sym] -= 1
    if menc[sym] <= 0:
      del menc[sym]

  hist_comp = historial.get("historial_completo", {})
  rep_json = Counter(
      str(r.get("ticker") or "").strip().upper()
      for r in hist_comp.values()
      if r.get("ticker") and str(r.get("ticker")).strip().upper() not in EXCLUDED_SYNTHETIC_B
  )
  rep_map = Counter(rep_excel or {})
  for tk, cnt in rep_json.items():
    rep_map[tk] = max(rep_map[tk], cnt)

  mapa = {}
  cand = []
  for t in tickers:
    sym = t.get("symbol", "")
    if not sym.endswith("USDT") or sym not in activos:
      continue
    base = sym[:-4]
    if es_ticker_excluido_spot(base):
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
  for sym_old in list(posta.keys()):
    if sym_old.endswith("USDT") and sym_old[:-4] in EXCLUDED_SYNTHETIC_B:
      del posta[sym_old]

  hoy_iso = ahora_art().strftime("%Y-%m-%d")
  hoy_corta = ahora_art().strftime("%d/%m")
  alertas = []

  posta_ordenadas = sorted(
      [s for s in posta.keys() if s in mapa],
      key=lambda s: (int(posta[s].get("etapa", 1)), float(posta[s].get("var_seq", 0.0))),
      reverse=True,
  )[:20]
  cand_ord = sorted(cand, key=lambda x: (x["es_repesca"], x["presion"]), reverse=True)[:15]
  simbolos_a_analizar = posta_ordenadas + [
      it["symbol"] for it in cand_ord if it["symbol"] not in posta
  ]
  print(f"⚡ [+{time.time()-t0:.1f}s] Analizando {len(set(simbolos_a_analizar))} pares en paralelo...")
  tec_cache = analizar_lote_paralelo(simbolos_a_analizar, max_workers=6)
  print(f"📊 [+{time.time()-t0:.1f}s] Análisis técnico completado ({len(tec_cache)} pares).")

  for sym in posta_ordenadas:
    info = posta[sym]
    mkt = mapa.get(sym)
    if not mkt:
      continue
    tec = tec_cache.get(sym) or {"ok": False}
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
      info["vio_amarillo"] = True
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
      info["fecha_graduacion_rojo"] = hoy_iso
      if not info.get("alerta_a3"):
        info["alerta_a3"] = True
        alertas.append({
            "base": sym[:-4],
            "etapa": 3,
            "prob": max(94, tec["probabilidad_pct"]),
            "fecha_corta": info.get("fecha_corta", hoy_corta),
            "p_ini": p_ini,
            "p_act": p_act,
            "var_seq": var_seq,
            "motivo": f"Escalada a 3⭐⭐⭐ ROJO ({var_seq:+.1f}% vs base) ➔ Pasa a Pre-Explosión Verde",
        })

    rep_ef = max(int(info.get("rep_efectiva", 1)), rep_map.get(sym[:-4], 0) + 1)
    en_conf = bool(info.get("en_confluencia") or (sym[:-4] in mapa_pre))
    prob_final = max(94, tec["probabilidad_pct"]) if etapa == 3 else tec["probabilidad_pct"]
    info.update({
        "etapa": etapa,
        "estrellas": etapa,
        "precio_actual": p_act,
        "var_seq": round(var_seq, 2),
        "prob_actual": prob_final,
        "conv_hist": _conv_historica_estimada(rep_ef, etapa, en_conf),
        "rep_efectiva": rep_ef,
        "en_confluencia": en_conf,
        "tec": tec,
    })
    posta[sym] = info

  verdes_fmt = []
  for it in cand_ord:
    sym, base = it["symbol"], it["base"]
    if sym in posta:
      continue
    tec = tec_cache.get(sym) or {"ok": False}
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
        "vio_verde": True,
        "vio_amarillo": False,
        "rep_efectiva": rep_ef,
        "en_confluencia": en_conf,
        "motivo": f"Setup limpio en {tec['estructura_1d']} ({tec['fib_tag']})",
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
        "fecha_iso": hoy_iso,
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
    rep_ef = max(int(d.get("rep_efectiva", 1)), rep_map.get(sym[:-4], 0) + 1)
    en_conf = bool(d.get("en_confluencia", False))
    p_ini_it = float(d.get("precio_inicio", mkt["precio_f"]))
    p_act_it = float(mkt["precio_f"])
    var_seq_it = round(((p_act_it - p_ini_it) / p_ini_it) * 100, 2) if p_ini_it > 0 else 0.0
    prob_it = max(94, int(d.get("prob_actual", 94))) if et == 3 else int(d.get("prob_actual", 50))
    graduada_hoy = (
        et == 3 and str(d.get("fecha_graduacion_rojo") or d.get("fecha_iso") or hoy_iso)[:10] == hoy_iso
    )

    if et == 3:
      motivo_ok = (
          f"🚀 GRADUADA HOY {hoy_corta} ({var_seq_it:+.2f}%) ➔ PASA A PRE-EXPLOSIÓN ETAPA VERDE | Rep Hist: {rep_ef}"
          if graduada_hoy
          else f"🛡️ Certificada IA ({prob_it}%) [PRIORIDAD_MAXIMA 69.8% | APROBADA_A_PRE_EXPLOSION]: Rep {rep_ef}"
      )
    elif et == 2:
      motivo_ok = d.get("motivo") or f"⏳ Escalando en Amarillo ({var_seq_it:+.2f}%) | Rep Hist: {rep_ef}"
    else:
      motivo_ok = d.get("motivo") or f"Setup limpio en {tec.get('estructura_1d', '1d')} ({tec.get('fib_tag', 'Fib N/D')})"

    item_p = {
        "symbol": sym,
        "base": sym[:-4],
        "estrellas": et,
        "probabilidad_pct": prob_it,
        "conv_hist": float(d.get("conv_hist", _conv_historica_estimada(rep_ef, et, en_conf))),
        "rep_efectiva": rep_ef,
        "en_confluencia": en_conf,
        "graduada_hoy": graduada_hoy,
        "vio_verde": bool(d.get("vio_verde", True)),
        "vio_amarillo": bool(d.get("vio_amarillo", et >= 2)),
        "precio_inicio": p_ini_it,
        "precio_f": p_act_it,
        "cambio_f": float(mkt["cambio_f"]),
        "var_seq": var_seq_it,
        "fecha_corta": d.get("fecha_corta", hoy_corta),
        "fecha_iso": d.get("fecha_iso", hoy_iso),
        "motivo_ia": motivo_ok,
        "var_1h": tec.get("var_1h", 0.0),
        "rsi_1h": tec.get("rsi_1h", 50.0),
        "estructura_1d": tec.get("estructura_1d", "1d"),
        "fib_tag": tec.get("fib_tag", "Fib N/D"),
    }
    if et == 2:
      amarillas_fmt.append(item_p)
    elif et == 3:
      rojas_fmt.append(item_p)

  historial["mencionadas"] = menc
  historial["posta"] = posta
  guardar_historial(historial)
  dictamen = "Ciclo Cazador Táctico activo (SPOT PURO): prioridad a recurrencia, escalada y confluencia."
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

  keys_borrar = []
  for k_old, r_old in list(hist_comp.items()):
    tk_old = str(r_old.get("ticker") or r_old.get("symbol", "")[:-4]).strip().upper()
    if tk_old in EXCLUDED_SYNTHETIC_B:
      keys_borrar.append(k_old)
      continue
    pi_old = float(r_old.get("precio_inicio") or 0.0)
    pa_old = float(r_old.get("precio_actual") or 0.0)
    pm_old = float(r_old.get("precio_max") or 0.0)
    if pi_old <= 0:
      pi_fix = pa_old if pa_old > 0 else pm_old
      if pi_fix > 0:
        r_old["precio_inicio"] = pi_fix
        if pm_old < pi_fix:
          r_old["precio_max"] = max(pi_fix, pa_old)
      else:
        keys_borrar.append(k_old)
  for kb in keys_borrar:
    hist_comp.pop(kb, None)

  for grp in ("ROJO", "AMARILLO", "VERDE"):
    for it in grupos.get(grp, []):
      sym = it["symbol"]
      base = str(it.get("base", sym[:-4])).strip().upper()
      if base in EXCLUDED_SYNTHETIC_B:
        continue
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
      p_ini_final = float(prev.get("precio_inicio") or 0.0) or p_ini
      var_act = round(((p_act - p_ini_final) / p_ini_final) * 100, 2) if p_act > 0 else 0.0
      max_g = max(float(prev.get("max_gain_pct") or 0.0), max(0.0, var_act))
      max_dd = min(float(prev.get("max_dd_pct") or 0.0), min(0.0, var_act))

      hist_comp[key] = {
          "id": key,
          "symbol": sym,
          "ticker": base,
          "fecha_deteccion": hoy_iso,
          "fecha_inicio_posta": str(it.get("fecha_iso") or hoy_iso)[:10],
          "etapa_max": max(prev_et, et_max),
          "etiqueta_etapa": et_lbl if et_max >= prev_et else prev.get("etiqueta_etapa", et_lbl),
          "vio_verde": bool(it.get("vio_verde", True)),
          "vio_amarillo": bool(it.get("vio_amarillo", et_max >= 2)),
          "rep_efectiva": int(it.get("rep_efectiva", 1)),
          "precio_inicio": p_ini_final,
          "precio_actual": p_act,
          "precio_max": max(float(prev.get("precio_max") or 0.0), p_ini_final, p_act),
          "precio_min": min(float(prev.get("precio_min") or p_ini_final), p_ini_final, p_act if p_act > 0 else p_ini_final),
          "max_gain_pct": max_g,
          "max_dd_pct": max_dd,
          "estructura_1d": it.get("estructura_1d", "1d"),
          "fib_tag": it.get("fib_tag", "Fib N/D"),
          "rsi_1h": float(it.get("rsi_1h") or 50.0),
          "en_confluencia": bool(it.get("en_confluencia") or (base in mapa_pre)),
          "resultado_real": (
              "GANADORA_OBJETIVO (>=+10%)"
              if max_g >= 10.0
              else ("REBOTE_EXITOSO (>=+8%)" if max_g >= 8.0 else "EN_MADURACION (<=3d)")
          ),
          "origen_dato": "Bot Cazador Táctico",
          "motivo": it.get("motivo_ia") or "",
      }

  guardar_historial(historial)
  return hist_comp


def ejecutar_asistente_ia_tactico(hist_comp, grupos):
  corte_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
  regs = list(hist_comp.values())
  total = len(regs)
  exitosos = [r for r in regs if float(r.get("max_gain_pct") or 0.0) >= 6.0]
  tasa_exito = round((len(exitosos) / total) * 100, 1) if total > 0 else 0.0
  activas = []
  for grp in ("ROJO", "AMARILLO", "VERDE"):
    for it in grupos.get(grp, []):
      _, etapa_lbl, est_num = _etapa_con_estrellas(grp)
      blindaje = max(94, int(it.get("probabilidad_pct", 94))) if est_num == 3 else int(it.get("probabilidad_pct", 50))
      accion = "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)" if est_num == 3 else grp
      activas.append({
          "ticker": it.get("base", ""),
          "etapa_base": grp,
          "etapa_actual": etapa_lbl,
          "estrellas": est_num,
          "graduada_hoy": bool(it.get("graduada_hoy", est_num == 3)),
          "blindaje_pct": blindaje,
          "precio_inicio": float(it.get("precio_inicio") or 0.0),
          "precio_actual": float(it.get("precio_f") or 0.0),
          "var_seq_pct": float(it.get("var_seq") or 0.0),
          "estructura_1d": it.get("estructura_1d", "Suelo / Base 1d"),
          "fib_tag": it.get("fib_tag", "Fib N/D"),
          "stop_sugerido_pct": LEYES_CONFIG["STOP_OPTIMO_PCT"],
          "accion_matriz": accion,
          "dictamen_ia": it.get("motivo_ia", ""),
      })
  return {
      "fecha_actualizacion": corte_art,
      "corte_vivo_art": corte_art,
      "spot_puro_only": True,
      "excluidos_sinteticos_count": len(EXCLUDED_SYNTHETIC_B),
      "excel_maestro": EXCEL_TACTICO_FILE,
      "total_senales_historicas": total,
      "tasa_exito_6pct": tasa_exito,
      "stop_optimo_sugerido_pct": LEYES_CONFIG["STOP_OPTIMO_PCT"],
      "senales_activas_evaluadas": activas,
  }


# ==============================================================================
# EXCEL MAESTRO V6 (14 HOJAS CONECTADAS • SIN PÉRDIDA DE UNIVERSO NI RESIDUOS)
# ==============================================================================
def _ultima_fila_real(ws, col_idx=2, start_row=5):
  for r in range(ws.max_row, start_row - 1, -1):
    if ws.cell(r, col_idx).value not in (None, ""):
      return r
  return start_row - 1


def _actualizar_hoja_2_radar_activo(ws2, reporte_ia, mapa_mkt, hoy_dt):
  THIN = Side(style="thin", color="CBD5E1")
  BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

  FONT_TICKER_ROJO = Font(name="Calibri", size=10, bold=True, color="0F172A")
  FONT_TICKER_BASE = Font(name="Calibri", size=10, bold=False, color="1E293B")

  FILL_ZEBRA = PatternFill("solid", fgColor="F8FAFC")
  FILL_NONE = PatternFill(fill_type=None)

  FILL_ROJO = PatternFill("solid", fgColor="FEE2E2")
  FONT_ROJO = Font(name="Calibri", size=10, bold=True, color="991B1B")

  FILL_AMARILLO = PatternFill("solid", fgColor="FEF3C7")
  FONT_AMARILLO = Font(name="Calibri", size=10, bold=True, color="92400E")

  FILL_VERDE = PatternFill("solid", fgColor="DCFCE7")
  FONT_VERDE = Font(name="Calibri", size=10, bold=True, color="166534")

  FILL_PRE_EXP = PatternFill("solid", fgColor="BBF7D0")
  FONT_PRE_EXP = Font(name="Calibri", size=10, bold=True, color="14532D")

  existentes_radar = {}
  last_r2 = _ultima_fila_real(ws2, col_idx=1, start_row=5)
  for r in range(5, last_r2 + 1):
    tk = str(ws2.cell(r, 1).value or "").strip().upper()
    if not tk or not re.match(r"^[A-Z0-9]+$", tk) or tk in EXCLUDED_SYNTHETIC_B:
      continue
    et_base, et_lbl, est_num = _etapa_con_estrellas(ws2.cell(r, 2).value)
    b_raw = ws2.cell(r, 3).value
    blindaje_dec = float(b_raw) if isinstance(b_raw, (int, float)) else 0.62
    if blindaje_dec > 1.0:
      blindaje_dec = round(blindaje_dec / 100.0, 4)
    p_ini = float(ws2.cell(r, 4).value or 0.0)
    p_act = float(ws2.cell(r, 5).value or p_ini)
    est_1d = str(ws2.cell(r, 7).value or "Suelo / Base 1d").strip()
    fib_t = str(ws2.cell(r, 8).value or "Fib N/D").strip()
    accion_m = str(ws2.cell(r, 10).value or et_base).strip()
    dict_ia = str(ws2.cell(r, 11).value or "").strip()

    mkt = (mapa_mkt or {}).get(f"{tk}USDT")
    if mkt and float(mkt.get("precio_f") or 0.0) > 0:
      p_act = float(mkt["precio_f"])
    if p_ini <= 0:
      p_ini = p_act

    if est_num == 3:
      blindaje_dec = max(0.89, blindaje_dec)
      accion_m = "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)"

    existentes_radar[tk] = {
        "ticker": tk,
        "etapa_base": et_base,
        "etapa_actual": et_lbl,
        "estrellas": est_num,
        "graduada_hoy": "GRADUADA HOY" in dict_ia.upper(),
        "blindaje_dec": blindaje_dec,
        "precio_inicio": p_ini,
        "precio_actual": p_act,
        "estructura_1d": est_1d,
        "fib_tag": fib_t,
        "stop_dec": round(LEYES_CONFIG["STOP_OPTIMO_PCT"] / 100.0, 4),
        "accion_matriz": accion_m,
        "dictamen_ia": dict_ia,
        "orden_previo": r,
    }

  for idx_new, a in enumerate(reporte_ia.get("senales_activas_evaluadas") or []):
    tk = str(a.get("ticker") or "").strip().upper()
    if not tk or tk in EXCLUDED_SYNTHETIC_B:
      continue
    et_base, et_lbl, est_num = _etapa_con_estrellas(a.get("etapa_actual"))
    b_dec = round(float(a.get("blindaje_pct", 50)) / 100.0, 4)
    if est_num == 3:
      b_dec = max(0.89, b_dec)
    p_ini = float(a.get("precio_inicio") or 0.0)
    p_act = float(a.get("precio_actual") or p_ini)
    if p_ini <= 0:
      p_ini = p_act
    accion_m = "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)" if est_num == 3 else (a.get("accion_matriz") or et_base)

    prev_r = existentes_radar.get(tk)
    existentes_radar[tk] = {
        "ticker": tk,
        "etapa_base": et_base,
        "etapa_actual": et_lbl,
        "estrellas": est_num,
        "graduada_hoy": bool(a.get("graduada_hoy", est_num == 3)),
        "blindaje_dec": max(b_dec, prev_r["blindaje_dec"]) if (prev_r and est_num == 3) else b_dec,
        "precio_inicio": prev_r["precio_inicio"] if (prev_r and prev_r["precio_inicio"] > 0 and est_num >= prev_r["estrellas"]) else p_ini,
        "precio_actual": p_act,
        "estructura_1d": a.get("estructura_1d") or (prev_r["estructura_1d"] if prev_r else "Suelo / Base 1d"),
        "fib_tag": a.get("fib_tag") or (prev_r["fib_tag"] if prev_r else "Fib N/D"),
        "stop_dec": round(LEYES_CONFIG["STOP_OPTIMO_PCT"] / 100.0, 4),
        "accion_matriz": accion_m,
        "dictamen_ia": a.get("dictamen_ia") or (prev_r["dictamen_ia"] if prev_r else ""),
        "orden_previo": -100 + idx_new,
    }

  lista_final = sorted(
      existentes_radar.values(),
      key=lambda x: (
          0 if (x["estrellas"] == 3 and x["graduada_hoy"]) else (1 if x["estrellas"] == 3 else (2 if x["estrellas"] == 2 else 3)),
          -x["blindaje_dec"],
          x["orden_previo"],
      ),
  )

  rojas_lista = [x["ticker"] for x in lista_final if x["estrellas"] == 3]
  rojas_hoy = [x["ticker"] for x in lista_final if x["estrellas"] == 3 and x["graduada_hoy"]]
  fecha_corta = hoy_dt.strftime("%d/%m/%Y")
  if rojas_hoy:
    ws2["A2"] = (
        f"Diagnóstico Global IA ({fecha_corta}): Las {len(rojas_hoy)} monedas graduadas a ROJO hoy "
        f"({', '.join(rojas_hoy[:12])}) pasan directo a PRE-EXPLOSIÓN ETAPA VERDE."
    )
  else:
    ws2["A2"] = (
        f"Diagnóstico Global IA ({ahora_art().strftime('%d/%m/%Y %H:%M ART')}): "
        f"{len(lista_final)} monedas SPOT activas en Radar • {len(rojas_lista)} en ROJO ➔ PRE-EXPLOSIÓN ETAPA VERDE | "
        f"Stop óptimo: {LEYES_CONFIG['STOP_OPTIMO_PCT']:.1f}%."
    )

  for idx, item in enumerate(lista_final, 5):
    est = item["estrellas"]
    zebra = FILL_ZEBRA if idx % 2 == 1 else FILL_NONE
    vals2 = [
        item["ticker"],
        item["etapa_actual"],
        item["blindaje_dec"],
        item["precio_inicio"],
        item["precio_actual"],
        f"=IF(D{idx}>0,(E{idx}-D{idx})/D{idx},0)",
        item["estructura_1d"],
        item["fib_tag"],
        item["stop_dec"],
        item["accion_matriz"],
        item["dictamen_ia"],
    ]
    for ci, v in enumerate(vals2, 1):
      c = ws2.cell(idx, ci, v)
      c.border = BORDER
      c.font = FONT_TICKER_ROJO if (ci == 1 and est == 3) else FONT_TICKER_BASE
      c.fill = zebra

      if ci == 2:
        if est == 3:
          c.fill = FILL_ROJO
          c.font = FONT_ROJO
        elif est == 2:
          c.fill = FILL_AMARILLO
          c.font = FONT_AMARILLO
        else:
          c.fill = FILL_VERDE
          c.font = FONT_VERDE
      elif ci == 10 and "PRE-EXPLOSIÓN" in str(v):
        c.fill = FILL_PRE_EXP
        c.font = FONT_PRE_EXP

      if ci in (3, 9):
        c.number_format = "0.0%"
      elif ci == 6:
        c.number_format = "+0.00%;-0.00%;0.00%"
      elif ci in (4, 5):
        c.number_format = "$#,##0.000000"

  ultima_escrita = 4 + len(lista_final)
  max_limpiar = max(ws2.max_row, ultima_escrita + 30)
  for r_cl in range(ultima_escrita + 1, max_limpiar + 1):
    for c_cl in range(1, 12):
      cell_cl = ws2.cell(r_cl, c_cl)
      cell_cl.value = None
      cell_cl.fill = FILL_NONE
      cell_cl.border = Border()


def _sincronizar_ganadoras_en_hoja_11(wb, hoy_dt):
  if "11_BITACORA_GANADORAS_VIVO" not in wb.sheetnames:
    return 0
  ws11 = wb["11_BITACORA_GANADORAS_VIVO"]
  ws11["K4"] = hoy_dt

  candidatos_bot = sorted(glob.glob("AUDITORIA_VERDE_GANADORAS_UNIFICADA*.xlsx"))
  if not candidatos_bot:
    return 0
  ruta_bot = candidatos_bot[-1]

  existentes = set()
  primera_libre = None
  max_r11 = max(ws11.max_row, 1254)
  for r in range(14, max_r11 + 1):
    f_val = ws11.cell(r, 2).value
    m_val = ws11.cell(r, 3).value
    if m_val:
      f_k = f_val.strftime("%Y-%m-%d") if hasattr(f_val, "strftime") else str(f_val)[:10]
      existentes.add((f_k, str(m_val).strip().upper()))
    elif primera_libre is None:
      primera_libre = r

  if primera_libre is None:
    primera_libre = max_r11 + 1

  last_r10 = (
      _ultima_fila_real(wb["10_VERDES_TRANSITO_LENTO"], col_idx=2, start_row=16)
      if "10_VERDES_TRANSITO_LENTO" in wb.sheetnames
      else 298
  )

  insertados = 0
  try:
    wb_g = openpyxl.load_workbook(ruta_bot, read_only=True, data_only=True)
    if "VINETAS_HISTORIAL_GANADORAS" not in wb_g.sheetnames:
      wb_g.close()
      return 0
    ws_vh = wb_g["VINETAS_HISTORIAL_GANADORAS"]
    nuevos = []
    for row in ws_vh.iter_rows(min_row=4, max_row=ws_vh.max_row, max_col=6, values_only=True):
      mon = str(row[2] or "").strip().upper()
      if not mon or not re.match(r"^[A-Z0-9]+$", mon):
        continue
      tipo = str(row[3] or "SPOT_PURO").strip().upper()
      if tipo != "SPOT_PURO" or mon in EXCLUDED_SYNTHETIC_B:
        continue
      f_s = str(row[1] or "").strip()[:10]
      if not f_s or (f_s, mon) in existentes:
        continue
      hist_txt = str(row[5] or "")
      m = re.search(r"Base\s+([0-9.]+)\s*->\s*Cierre\s+([0-9.]+)", hist_txt)
      p_base = float(m.group(1)) if m else 0.0
      p_cierre = float(m.group(2)) if m else 0.0
      nuevos.append((f_s, mon, tipo, p_base, p_cierre))
    wb_g.close()

    fila = primera_libre
    fin_r11 = max(max_r11, fila + len(nuevos))
    for f_s, mon, tipo, p_base, p_cierre in reversed(nuevos):
      f_d = _parsear_fecha_excel(f_s)
      ws11.cell(fila, 1, f'=IF(C{fila}="","",ROW()-13)')
      ws11.cell(fila, 2, datetime.combine(f_d, datetime.min.time())).number_format = "yyyy-mm-dd"
      ws11.cell(fila, 3, mon)
      ws11.cell(fila, 4, tipo)
      ws11.cell(fila, 5, p_base).number_format = "0.000000"
      ws11.cell(fila, 6, p_cierre).number_format = "0.000000"
      c_g = ws11.cell(fila, 7, f"=IF(AND(E{fila}>0,F{fila}>0),(F{fila}-E{fila})/E{fila},0)")
      c_g.number_format = "+0.00%;-0.00%;0.00%"
      ws11.cell(fila, 8, "BOT_GANADORAS_VIVO")
      ws11.cell(fila, 9, f'=IF(C{fila}="","",IF(COUNTIF(\'10_VERDES_TRANSITO_LENTO\'!$B$16:$B${last_r10},C{fila})>0,"✅ SÍ (PRE-EXP VERDE)","➖ FUERA DE RADAR"))')
      ws11.cell(fila, 10, f'=IF(C{fila}="","",IFERROR(INDEX(\'10_VERDES_TRANSITO_LENTO\'!$E$16:$E${last_r10},MATCH(C{fila},\'10_VERDES_TRANSITO_LENTO\'!$B$16:$B${last_r10},0)),"-"))')
      ws11.cell(fila, 11, f'=IF(C{fila}="","",IF(ISNUMBER(J{fila}),MAX(0,B{fila}-J{fila}),"-"))')
      ws11.cell(fila, 12, f'=IF(C{fila}="","",IFERROR(INDEX(\'10_VERDES_TRANSITO_LENTO\'!$I$16:$I${last_r10},MATCH(C{fila},\'10_VERDES_TRANSITO_LENTO\'!$B$16:$B${last_r10},0)),"Sin historial Pre-Exp"))')
      ws11.cell(fila, 13, f'=IF(C{fila}="","",COUNTIF($C$14:$C${fin_r11},C{fila}))')
      existentes.add((f_s, mon))
      fila += 1
      insertados += 1
  except Exception as e:
    print(f"⚠️ Aviso sincronizando bitácora ganadoras en V6: {e}")
  return insertados


def _actualizar_graduadas_en_hojas_7_y_10(wb, grupos, mapa_mkt, hoy_dt):
  hoy_date = hoy_dt.date()
  hoy_str = hoy_date.strftime("%Y-%m-%d")

  grad_existentes = set()
  last_r7 = 287
  if "7_SEGUIMIENTO_GRADUADAS_30D" in wb.sheetnames:
    ws7 = wb["7_SEGUIMIENTO_GRADUADAS_30D"]
    last_r7 = _ultima_fila_real(ws7, col_idx=2, start_row=5)
    for r in range(5, last_r7 + 1):
      mon = str(ws7.cell(r, 2).value or "").strip().upper()
      if not mon:
        continue
      grad_existentes.add(mon)
      mkt = mapa_mkt.get(f"{mon}USDT")
      if mkt:
        p_now = float(mkt["precio_f"])
        p_max_prev = float(ws7.cell(r, 10).value or 0.0)
        if p_now > p_max_prev:
          ws7.cell(r, 10).value = p_now

    for it in grupos.get("ROJO", []):
      mon = str(it.get("base") or "").strip().upper()
      if not mon or mon in grad_existentes or mon in EXCLUDED_SYNTHETIC_B:
        continue
      p_ini = float(it.get("precio_inicio") or it.get("precio_f") or 0.0)
      p_act = float(it.get("precio_f") or p_ini)
      if p_ini <= 0:
        continue
      f_det_str = str(it.get("fecha_iso") or hoy_str)[:10]
      prob_ia = round(max(94, float(it.get("probabilidad_pct", 94))) / 100.0, 4)
      seq = "SI (🟢->🟡->🔴)" if (it.get("vio_verde") and it.get("vio_amarillo")) else "PARCIAL (🔴)"
      last_r7 += 1
      r_new = last_r7
      ws7.cell(r_new, 1, r_new - 4)
      ws7.cell(r_new, 2, mon)
      ws7.cell(r_new, 3, f_det_str)
      ws7.cell(r_new, 4, p_ini)
      ws7.cell(r_new, 5, hoy_str)
      ws7.cell(r_new, 6, p_act)
      ws7.cell(r_new, 7, prob_ia)
      ws7.cell(r_new, 8, seq)
      ws7.cell(r_new, 9, "✅ SÍ ➔ PRE-EXPLOSIÓN (ETAPA VERDE)")
      ws7.cell(r_new, 10, max(p_ini, p_act))
      ws7.cell(r_new, 11, f"=IF(D{r_new}>0,(J{r_new}-D{r_new})/D{r_new},0)")
      ws7.cell(r_new, 12, 0.0)
      ws7.cell(r_new, 13, f"=ROUND(L{r_new}/24,1)")
      ws7.cell(r_new, 14, f"🚀 GRADUADA {hoy_date.strftime('%d/%m')} ➔ PRE-EXP VERDE")
      grad_existentes.add(mon)

  if "10_VERDES_TRANSITO_LENTO" in wb.sheetnames:
    ws10 = wb["10_VERDES_TRANSITO_LENTO"]
    ws10["N4"] = hoy_dt
    last_r10 = _ultima_fila_real(ws10, col_idx=2, start_row=16)
    last_r11 = (
        max(_ultima_fila_real(wb["11_BITACORA_GANADORAS_VIVO"], col_idx=3, start_row=14), 1254)
        if "11_BITACORA_GANADORAS_VIVO" in wb.sheetnames
        else 1254
    )
    existentes_10 = set()
    for r in range(16, last_r10 + 1):
      mon = str(ws10.cell(r, 2).value or "").strip().upper()
      if mon:
        existentes_10.add(mon)

    for it in grupos.get("ROJO", []):
      mon = str(it.get("base") or "").strip().upper()
      if not mon or mon in existentes_10 or mon in EXCLUDED_SYNTHETIC_B:
        continue
      p_ini = float(it.get("precio_inicio") or it.get("precio_f") or 0.0)
      p_act = float(it.get("precio_f") or p_ini)
      if p_ini <= 0:
        continue
      f_det_d = _parsear_fecha_excel(str(it.get("fecha_iso") or hoy_str)[:10])
      seq = "SI (🟢->🟡->🔴)" if (it.get("vio_verde") and it.get("vio_amarillo")) else "PARCIAL (🔴)"
      prob_ia = round(max(94, float(it.get("probabilidad_pct", 94))) / 100.0, 4)
      rep_h = int(it.get("rep_efectiva", 1))
      last_r10 += 1
      r_new = last_r10
      ws10.cell(r_new, 1, r_new - 15)
      ws10.cell(r_new, 2, mon)
      ws10.cell(r_new, 3, "VIRGEN (Aún No Ganadora)")
      ws10.cell(r_new, 4, f"=COUNTIF('11_BITACORA_GANADORAS_VIVO'!$C$14:$C${last_r11}, B{r_new})")
      c_fd = ws10.cell(r_new, 5, datetime.combine(f_det_d, datetime.min.time()))
      c_fd.number_format = "yyyy-mm-dd"
      c_fg = ws10.cell(r_new, 6, hoy_dt)
      c_fg.number_format = "yyyy-mm-dd"
      ws10.cell(r_new, 7, f"=MAX(0, $N$4 - E{r_new})")
      ws10.cell(r_new, 8, seq)
      ws10.cell(r_new, 9, f'=IF(LEFT(H{r_new},6)="SI (🟢","TIER 1 • ÉLITE VERDE COMPLETA (🟢→🟡→🔴)",IF(OR(LEFT(H{r_new},11)="PARCIAL (🟢",LEFT(H{r_new},11)="PARCIAL (🟡"),"TIER 2 • ESCALADA PARCIAL (🟢/🟡→🔴)",IF(AND(G{r_new}>=16,G{r_new}<=30),"TIER 3 • TRÁNSITO LENTO MADURO (16–30d 🔴)",IF(G{r_new}>30,"TIER 4 • ACUMULACIÓN LARGA (>30d 🔴)","TIER 5 • SALTO DIRECTO RECIENTE (0–15d 🔴)"))))')
      ws10.cell(r_new, 10, rep_h)
      ws10.cell(r_new, 11, f"=IFERROR(INDEX('7_SEGUIMIENTO_GRADUADAS_30D'!$D$5:$D${last_r7}, MATCH(B{r_new}, '7_SEGUIMIENTO_GRADUADAS_30D'!$B$5:$B${last_r7}, 0)), {p_ini})")
      ws10.cell(r_new, 12, f"=IFERROR(INDEX('7_SEGUIMIENTO_GRADUADAS_30D'!$J$5:$J${last_r7}, MATCH(B{r_new}, '7_SEGUIMIENTO_GRADUADAS_30D'!$B$5:$B${last_r7}, 0)), {max(p_ini, p_act)})")
      ws10.cell(r_new, 13, f"=IF(K{r_new}>0, (L{r_new}-K{r_new})/K{r_new}, 0)")
      ws10.cell(r_new, 14, prob_ia)
      ws10.cell(r_new, 15, f"=IFERROR(INDEX($F$6:$F$10, MATCH(I{r_new}, $A$6:$A$10, 0)), 0.85)")
      ws10.cell(r_new, 16, "NO")
      ws10.cell(r_new, 17, f'=IF(OR(D{r_new}>0, P{r_new}="SÍ", M{r_new}>=0.10), "✅ SÍ - GANADORA CONFIRMADA", IF(G{r_new}>45, "⚠️ VENCIDA (>45D SIN ROMPER)", "⏳ EN TRÁNSITO ACTIVO"))')
      ws10.cell(r_new, 18, f'=IF(LEFT(Q{r_new},4)="⏳ EN", IF(AND(G{r_new}>=10, G{r_new}<=30), "🎯 VENTANA ÓPTIMA COMPRA SILENCIOSA (10–30d)", "🌱 EN CARGA TEMPRANA • VIGILAR SOPORTE 1D"), IF(AND(D{r_new}=0, LEFT(C{r_new},11)<>"REINCIDENTE", OR(LEFT(H{r_new},6)="SI (🟢", LEFT(H{r_new},11)="PARCIAL (🟢")), "🔥 CANDIDATA VIRGEN TOP GANADORAS • VIGILAR 2ª OLA", "🏆 YA CORONÓ GANADORA • ESPERAR RETROCESO PISO"))')
      existentes_10.add(mon)

    for r_all in range(6, last_r10 + 1):
      for c_all in range(2, 19):
        val_f = ws10.cell(r_all, c_all).value
        if isinstance(val_f, str) and val_f.startswith("="):
          val_f = re.sub(
              r"('7_SEGUIMIENTO_GRADUADAS_30D'!\$[A-Z]+\$)(\d+)",
              lambda m: f"{m.group(1)}{last_r7}" if int(m.group(2)) > 10 else m.group(0),
              val_f,
          )
          val_f = re.sub(
              r"(\$[A-Z]+\$)(\d+)",
              lambda m: f"{m.group(1)}{last_r10}" if 200 <= int(m.group(2)) < 1000 else m.group(0),
              val_f,
          )
          ws10.cell(r_all, c_all).value = val_f


def _actualizar_registro_diario_hoja_9(wb, ws3, last_r3, grupos, hoy_dt):
  if "9_REGISTRO_DIARIO_HISTORICO" not in wb.sheetnames:
    return
  ws9 = wb["9_REGISTRO_DIARIO_HISTORICO"]
  hoy_date = hoy_dt.date()

  tot_s = verdes = amarillas = rojas = reb8 = gan10 = 0
  rojas_dia = []
  destacadas_map = {}
  for r in range(5, last_r3 + 1):
    f_val = ws3.cell(r, 2).value
    f_d = _parsear_fecha_excel(f_val)
    if f_d != hoy_date:
      continue
    mon = str(ws3.cell(r, 6).value or "").strip().upper()
    if mon in EXCLUDED_SYNTHETIC_B:
      continue
    tot_s += 1
    cat = str(ws3.cell(r, 7).value or "").upper()
    p_i = float(ws3.cell(r, 9).value or 0.0)
    p_m = float(ws3.cell(r, 14).value or p_i)
    sub = ((p_m - p_i) / p_i) if p_i > 0 else 0.0
    if cat == "VERDE":
      verdes += 1
    elif cat == "AMARILLA":
      amarillas += 1
    elif cat == "ROJA":
      rojas += 1
      if mon and mon not in rojas_dia:
        rojas_dia.append(mon)
    if sub >= 0.08:
      reb8 += 1
    if sub >= 0.10:
      gan10 += 1
    if mon:
      prev_info = destacadas_map.get(mon)
      if prev_info is None or sub > prev_info[0] or (cat == "ROJA" and prev_info[1] != "ROJA"):
        destacadas_map[mon] = (sub, cat)

  for it in grupos.get("ROJO", []):
    b = str(it.get("base", "")).upper()
    if b and b not in rojas_dia and b not in EXCLUDED_SYNTHETIC_B:
      rojas_dia.append(b)

  rojas_txt = ", ".join(rojas_dia) if rojas_dia else "-"
  top_dest = sorted(
      destacadas_map.items(),
      key=lambda kv: (kv[1][0] >= 0.05, kv[1][1] == "ROJA", kv[1][0]),
      reverse=True,
  )[:10]
  dest_txt = ", ".join(
      f"{m} ({s*100:+.1f}%)" if s >= 0.03 else f"{m} ({c})"
      for m, (s, c) in top_dest
  ) or "-"

  last_r9 = _ultima_fila_real(ws9, col_idx=1, start_row=5)
  fila_hoy = None
  for r in range(5, last_r9 + 1):
    if _parsear_fecha_excel(ws9.cell(r, 1).value) == hoy_date:
      fila_hoy = r
      break
  if fila_hoy is None:
    ws9.insert_rows(5)
    fila_hoy = 5

  c_f = ws9.cell(fila_hoy, 1, hoy_dt)
  c_f.number_format = "yyyy-mm-dd"
  ws9.cell(fila_hoy, 2, DIAS_SEMANA_ES.get(hoy_date.weekday(), ""))
  ws9.cell(fila_hoy, 3, tot_s)
  ws9.cell(fila_hoy, 4, verdes)
  ws9.cell(fila_hoy, 5, amarillas)
  ws9.cell(fila_hoy, 6, rojas)
  ws9.cell(fila_hoy, 7, reb8)
  ws9.cell(fila_hoy, 8, gan10)
  ws9.cell(fila_hoy, 9, rojas_txt)
  ws9.cell(fila_hoy, 10, dest_txt)


def _actualizar_ranking_monedas_hoja_4(wb, ws3, last_r3):
  if "4_RANKING_MONEDAS" not in wb.sheetnames:
    return
  ws4 = wb["4_RANKING_MONEDAS"]
  per_b4 = "2026-12"
  if "1_RESUMEN_MENSUAL_IA" in wb.sheetnames:
    per_b4 = str(wb["1_RESUMEN_MENSUAL_IA"]["B4"].value or "2026-12").strip()

  stats = {}
  for r in range(5, last_r3 + 1):
    mon = str(ws3.cell(r, 6).value or "").strip().upper()
    if not mon or mon in EXCLUDED_SYNTHETIC_B:
      continue
    per = str(ws3.cell(r, 3).value or "").strip()
    f_d = _parsear_fecha_excel(ws3.cell(r, 2).value)
    cat = str(ws3.cell(r, 7).value or "VERDE").strip().upper()
    p_i = float(ws3.cell(r, 9).value or 0.0)
    p_m = float(ws3.cell(r, 14).value or p_i)
    sub = ((p_m - p_i) / p_i) if p_i > 0 else 0.0
    dd = float(ws3.cell(r, 16).value or 0.0)
    tp = float(ws3.cell(r, 17).value or 0.0)
    ord_m = str(ws3.cell(r, 18).value or "").upper()
    conf = str(ws3.cell(r, 35).value or "").upper().startswith("SÍ")

    st = stats.setdefault(mon, {
        "rep": 0, "rep_b4": 0, "v": 0, "a": 0, "r": 0,
        "f1": f_d, "f2": f_d, "max_sub": sub, "min_dd": dd,
        "tp_sum": 0.0, "sub1": 0, "reb8": 0, "conf": False,
    })
    st["rep"] += 1
    if per == per_b4:
      st["rep_b4"] += 1
    if cat == "VERDE":
      st["v"] += 1
    elif cat == "AMARILLA":
      st["a"] += 1
    elif cat == "ROJA":
      st["r"] += 1
    if f_d < st["f1"]:
      st["f1"] = f_d
    if f_d > st["f2"]:
      st["f2"] = f_d
    st["max_sub"] = max(st["max_sub"], sub)
    st["min_dd"] = min(st["min_dd"], dd)
    st["tp_sum"] += tp
    if "SUBIÓ" in ord_m:
      st["sub1"] += 1
    if sub >= 0.08:
      st["reb8"] += 1
    if conf:
      st["conf"] = True

  ordenadas = sorted(stats.items(), key=lambda kv: (-kv[1]["rep"], -kv[1]["r"], kv[0]))
  for idx, (mon, st) in enumerate(ordenadas, 5):
    tot = max(1, st["rep"])
    dom = "ROJA" if (st["r"] >= st["a"] and st["r"] >= st["v"] and st["r"] > 0) else ("AMARILLA" if st["a"] >= st["v"] and st["a"] > 0 else "VERDE")
    diag = "RUNNER VALIDADO" if st["reb8"] >= 3 else ("POTENCIAL ALTA" if st["r"] > 0 else "EN SEGUIMIENTO")
    esc_s = "SI (ROJA)" if st["r"] > 0 else ("PARCIAL (AMARILLA)" if st["a"] > 0 else "NO")
    pase_s = "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)" if (st["rep"] >= 3 and st["r"] > 0) else "RETENER / VIGILAR"

    ws4.cell(idx, 1, idx - 4)
    ws4.cell(idx, 2, mon)
    ws4.cell(idx, 3, st["rep"])
    ws4.cell(idx, 4, st["rep_b4"])
    ws4.cell(idx, 5, st["v"])
    ws4.cell(idx, 6, st["a"])
    ws4.cell(idx, 7, st["r"])
    ws4.cell(idx, 8, round(st["v"] / tot, 4))
    ws4.cell(idx, 9, datetime.combine(st["f1"], datetime.min.time())).number_format = "yyyy-mm-dd"
    ws4.cell(idx, 10, datetime.combine(st["f2"], datetime.min.time())).number_format = "yyyy-mm-dd"
    ws4.cell(idx, 11, round(st["max_sub"], 4))
    ws4.cell(idx, 12, round(st["min_dd"], 4))
    ws4.cell(idx, 13, round(st["tp_sum"] / tot, 1))
    ws4.cell(idx, 14, st["sub1"])
    ws4.cell(idx, 15, st["reb8"])
    ws4.cell(idx, 16, dom)
    ws4.cell(idx, 17, diag)
    ws4.cell(idx, 18, "SI" if st["rep"] >= 3 else "NO")
    ws4.cell(idx, 19, esc_s)
    ws4.cell(idx, 20, st["v"])
    ws4.cell(idx, 21, "SÍ (65.5%)" if st["conf"] else "NO")
    ws4.cell(idx, 22, pase_s)

  fin_r4 = 4 + len(ordenadas)
  for r_cl4 in range(fin_r4 + 1, ws4.max_row + 1):
    for c_cl4 in range(1, 23):
      cell4 = ws4.cell(r_cl4, c_cl4)
      cell4.value = None
      cell4.fill = PatternFill(fill_type=None)
      cell4.border = Border()


# ==============================================================================
# NUEVAS GRILLAS DIARIAS: 12_PASE_PREEXPLOSION_DIA, 13_AMARILLAS, 14_ROJAS
# ==============================================================================
def _cargar_mapa_ganadoras_top10(wb):
  registros = []
  candidatos_bot = sorted(glob.glob("AUDITORIA_VERDE_GANADORAS_UNIFICADA*.xlsx"))
  if candidatos_bot:
    try:
      wb_g = openpyxl.load_workbook(candidatos_bot[-1], read_only=True, data_only=True)
      if "VINETAS_HISTORIAL_GANADORAS" in wb_g.sheetnames:
        ws_vh = wb_g["VINETAS_HISTORIAL_GANADORAS"]
        for row in ws_vh.iter_rows(min_row=4, max_row=ws_vh.max_row, max_col=5, values_only=True):
          f_s = str(row[1] or "").strip()[:10]
          mon = str(row[2] or "").strip().upper()
          sub = float(row[4]) if isinstance(row[4], (int, float)) else 0.0
          if f_s and mon and mon not in EXCLUDED_SYNTHETIC_B:
            registros.append((f_s, mon, sub))
      wb_g.close()
    except Exception as e:
      print(f"⚠️ Aviso leyendo Ganadoras para 12/13/14: {e}")

  if not registros and "11_BITACORA_GANADORAS_VIVO" in wb.sheetnames:
    ws11 = wb["11_BITACORA_GANADORAS_VIVO"]
    for row in ws11.iter_rows(min_row=14, max_row=ws11.max_row, min_col=2, max_col=7, values_only=True):
      f_val, mon_val, _, _, p_b, p_c = row
      if not mon_val:
        continue
      f_s = f_val.strftime("%Y-%m-%d") if hasattr(f_val, "strftime") else str(f_val or "")[:10]
      mon = str(mon_val).strip().upper()
      sub = ((float(p_c) - float(p_b)) / float(p_b)) if (isinstance(p_b, (int, float)) and isinstance(p_c, (int, float)) and p_b > 0) else 0.0
      if f_s and mon and mon not in EXCLUDED_SYNTHETIC_B:
        registros.append((f_s, mon, sub))

  por_fecha = {}
  win_all = {}
  for f_s, mon, sub in registros:
    por_fecha.setdefault(f_s, []).append((sub, mon))
    win_all.setdefault(mon, []).append(f_s)

  win_t10 = {}
  for f_s, lista in por_fecha.items():
    for _, mon in sorted(lista, key=lambda x: x[0], reverse=True)[:10]:
      win_t10.setdefault(mon, []).append(f_s)

  return win_t10, win_all


def _escribir_grilla_semanal(wb, sheet_name, titulo_banner, banner_color, items_dedup):
  if sheet_name in wb.sheetnames:
    del wb[sheet_name]
  ws = wb.create_sheet(title=sheet_name)

  NAVY = "1E293B"
  SLATE = "334155"
  CARD_HDR = "E2E8F0"
  TOP10_BG = "BBF7D0"
  GAN_BG = "DCFCE7"
  AMBER_BG = "FEF3C7"
  ZEBRA = "F8FAFC"
  thin = Side(style="thin", color="CBD5E1")
  border = Border(left=thin, right=thin, top=thin, bottom=thin)

  MESES_UP = {k: v.upper() for k, v in MESES_ES.items()}
  DIAS_UP = {k + 1: v.upper() for k, v in DIAS_SEMANA_ES.items()}

  fechas = sorted({it["fecha"] for it in items_dedup})
  n_t10 = sum(1 for it in items_dedup if it["res"] == "TOP 10")
  n_gan = sum(1 for it in items_dedup if it["res"] == "GANADORA")
  n_8 = sum(1 for it in items_dedup if it["res"] == ">=+8%")
  n_no = sum(1 for it in items_dedup if it["res"] == "NO")

  ws.merge_cells("A1:AD1")
  ws["A1"] = titulo_banner
  ws["A1"].font = Font(name="Arial", size=12, bold=True, color="FFFFFF")
  ws["A1"].fill = PatternFill("solid", fgColor=banner_color)
  ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
  ws.row_dimensions[1].height = 28

  rango_txt = f"{fechas[0]} a {fechas[-1]}" if fechas else "sin datos"
  ws.merge_cells("A2:AD2")
  ws["A2"] = (
      f"Únicas (Fecha+Moneda): {len(items_dedup)} | Días: {len(fechas)} ({rango_txt}) | "
      f"TOP 10: {n_t10} | GANADORA: {n_gan} | >=+8%: {n_8} | NO: {n_no} | "
      f"Columnas: N° | NOMBRE | Base 0% | % Subida | Result."
  )
  ws["A2"].font = Font(name="Arial", size=9, italic=True, color="334155")
  ws["A2"].fill = PatternFill("solid", fgColor=CARD_HDR)
  ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
  ws.row_dimensions[2].height = 18

  semanas = {}
  for it in items_dedup:
    d_obj = _parsear_fecha_excel(it["fecha"])
    iy, iw, iwd = d_obj.isocalendar()
    it["d_obj"] = d_obj
    semanas.setdefault((iy, iw), {}).setdefault(iwd, []).append(it)

  cur_row = 4
  for iy, iw in sorted(semanas.keys()):
    dias_sem = semanas[(iy, iw)]
    wds = sorted(dias_sem.keys())
    slots = wds[:5]
    extra_slots = wds[5:]
    grupos_fila = [(slots, cur_row)]
    if extra_slots:
      max_h = max(len(dias_sem[wd]) for wd in slots) if slots else 0
      grupos_fila.append((extra_slots, cur_row + 3 + max_h + 1))

    max_block_end = cur_row
    for grp_wds, start_r in grupos_fila:
      ws.cell(start_r, 1, f"SEMANA {iy}-W{iw:02d}").font = Font(name="Arial", size=9, bold=True, color=NAVY)
      hdr_r, sub_r = start_r + 1, start_r + 2
      ws.row_dimensions[hdr_r].height = 20
      ws.row_dimensions[sub_r].height = 19

      max_len = 0
      for slot_idx, wd in enumerate(grp_wds):
        sub = sorted(dias_sem[wd], key=lambda x: (-x["subida"], x["moneda"]))
        d_obj = sub[0]["d_obj"]
        t10_d = sum(1 for x in sub if x["res"] == "TOP 10")
        gan_d = sum(1 for x in sub if x["res"] == "GANADORA")
        title = f"{d_obj.day} {MESES_UP.get(d_obj.month, '')} - {DIAS_UP.get(wd, '')} ({len(sub)} | T10:{t10_d} | G:{gan_d})"
        c0 = slot_idx * 6 + 1

        ws.merge_cells(start_row=hdr_r, start_column=c0, end_row=hdr_r, end_column=c0 + 4)
        ct = ws.cell(hdr_r, c0, title)
        ct.font = Font(name="Arial", size=9, bold=True, color="0F172A")
        ct.fill = PatternFill("solid", fgColor=CARD_HDR)
        ct.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for cc in range(c0, c0 + 5):
          ws.cell(hdr_r, cc).border = border

        for k, lbl in enumerate(["N°", "NOMBRE", "Base 0%", "% Subida", "Result."]):
          ch = ws.cell(sub_r, c0 + k, lbl)
          ch.font = Font(name="Arial", size=8, bold=True, color="FFFFFF")
          ch.fill = PatternFill("solid", fgColor=SLATE)
          ch.alignment = Alignment(horizontal="center", vertical="center")
          ch.border = border

        for i_r, r in enumerate(sub):
          rr = sub_r + 1 + i_r
          ws.row_dimensions[rr].height = 17
          res_v = r["res"]
          vals = [i_r + 1, r["moneda"], round(r["base"], 6), r["subida"], res_v]
          for k, v in enumerate(vals):
            cell = ws.cell(rr, c0 + k, v)
            cell.font = Font(name="Arial", size=8, bold=(k == 1 or (k == 4 and res_v == "TOP 10")))
            cell.border = border
            if k in (1, 4) and res_v == "TOP 10":
              cell.fill = PatternFill("solid", fgColor=TOP10_BG)
            elif k in (1, 4) and res_v == "GANADORA":
              cell.fill = PatternFill("solid", fgColor=GAN_BG)
            elif k in (1, 4) and res_v == ">=+8%":
              cell.fill = PatternFill("solid", fgColor=AMBER_BG)
            elif i_r % 2 == 1:
              cell.fill = PatternFill("solid", fgColor=ZEBRA)
            if k == 3:
              cell.number_format = "0.0%"
            elif k == 2:
              cell.number_format = "0.000000"
            cell.alignment = Alignment(
                horizontal="center" if k in (0, 4) else ("right" if k in (2, 3) else "left"),
                vertical="center",
            )
        max_len = max(max_len, len(sub))
      max_block_end = max(max_block_end, sub_r + max_len)
    cur_row = max_block_end + 3

  for slot_idx in range(5):
    c0 = slot_idx * 6 + 1
    ws.column_dimensions[get_column_letter(c0)].width = 5
    ws.column_dimensions[get_column_letter(c0 + 1)].width = 13
    ws.column_dimensions[get_column_letter(c0 + 2)].width = 12
    ws.column_dimensions[get_column_letter(c0 + 3)].width = 10
    ws.column_dimensions[get_column_letter(c0 + 4)].width = 10
    if slot_idx < 4:
      ws.column_dimensions[get_column_letter(c0 + 5)].width = 3
  ws.freeze_panes = "A4"


def _actualizar_grillas_diarias_12_13_14(wb, ws3, last_r3):
  win_t10, win_all = _cargar_mapa_ganadoras_top10(wb)
  buckets = {"12": {}, "13": {}, "14": {}}

  for r in range(5, last_r3 + 1):
    f_val = ws3.cell(r, 2).value
    f_s = f_val.strftime("%Y-%m-%d") if hasattr(f_val, "strftime") else str(f_val or "")[:10]
    mon = str(ws3.cell(r, 6).value or "").strip().upper()
    if not f_s or not mon or mon in EXCLUDED_SYNTHETIC_B:
      continue

    cat = str(ws3.cell(r, 7).value or "").strip().upper()
    p_ini = float(ws3.cell(r, 9).value or 0.0)
    p_max = float(ws3.cell(r, 14).value or p_ini)
    sub_val = ((p_max - p_ini) / p_ini) if (p_ini > 0 and p_max >= p_ini) else 0.0
    paso_txt = str(ws3.cell(r, 25).value or "").upper()
    es_pase_real = ("SÍ" in paso_txt) or ("SI" in paso_txt)

    if any(wd >= f_s for wd in win_t10.get(mon, [])):
      res = "TOP 10"
    elif any(wd >= f_s for wd in win_all.get(mon, [])):
      res = "GANADORA"
    elif sub_val >= 0.08:
      res = ">=+8%"
    else:
      res = "NO"

    def _put(b_key):
      clave = (f_s, mon)
      prev = buckets[b_key].get(clave)
      if prev is None or sub_val > prev["subida"]:
        buckets[b_key][clave] = {
            "fecha": f_s,
            "moneda": mon,
            "base": p_ini,
            "subida": sub_val,
            "res": res,
        }

    if es_pase_real:
      _put("12")
    if cat == "AMARILLA":
      _put("13")
    if cat == "ROJA":
      _put("14")

  _escribir_grilla_semanal(
      wb,
      "12_PASE_PREEXPLOSION_DIA",
      "CAZADOR TÁCTICO • PASE DIARIO REAL A PRE-EXPLOSIÓN (SOLO ¿PASÓ A PRE-EXP? = SÍ • OCT–DIC 2026)",
      "1E293B",
      list(buckets["12"].values()),
  )
  _escribir_grilla_semanal(
      wb,
      "13_AMARILLAS_POR_DIA",
      "CAZADOR TÁCTICO • MONEDAS AMARILLAS POR DÍA (VALIDADAS VS. TOP 10 GANADORAS BINANCE • OCT–DIC 2026)",
      "B45309",
      list(buckets["13"].values()),
  )
  _escribir_grilla_semanal(
      wb,
      "14_ROJAS_POR_DIA",
      "CAZADOR TÁCTICO • MONEDAS ROJAS POR DÍA (VALIDADAS VS. TOP 10 GANADORAS BINANCE • OCT–DIC 2026)",
      "991B1B",
      list(buckets["14"].values()),
  )


def actualizar_excel_tactico(hist_comp, grupos, reporte_ia, mapa_mkt=None, t0=0.0):
  if not os.path.exists(EXCEL_TACTICO_FILE):
    raise FileNotFoundError(
        f"❌ No se encontró {EXCEL_TACTICO_FILE}. Asegurate de tenerlo en la raíz del repositorio."
    )

  print(f"📂 [+{time.time()-t0:.1f}s] Abriendo {EXCEL_TACTICO_FILE}...")
  wb = openpyxl.load_workbook(EXCEL_TACTICO_FILE)
  ws2 = wb["2_RADAR_ACTIVO_IA"]
  ws3 = wb["3_REGISTRO_MAESTRO"]

  THIN = Side(style="thin", color="CBD5E1")
  BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
  hoy_dt = datetime.combine(ahora_art().date(), datetime.min.time())

  _actualizar_hoja_2_radar_activo(ws2, reporte_ia, mapa_mkt or {}, hoy_dt)

  last_r3 = _ultima_fila_real(ws3, col_idx=6, start_row=5)
  existentes = {}
  rep_total_col6 = Counter()
  for r in range(5, last_r3 + 1):
    f_val = ws3.cell(r, 2).value
    f_s = f_val.strftime("%Y-%m-%d") if isinstance(f_val, datetime) else str(f_val or "")[:10]
    mon = str(ws3.cell(r, 6).value or "").strip().upper()
    cat = str(ws3.cell(r, 7).value or "").strip().upper()
    if mon:
      rep_total_col6[mon] += 1
    if f_s and mon:
      existentes[(f_s, mon, cat)] = r

  hora_now = ahora_art().strftime("%H:%M")
  regs_ord = sorted(
      hist_comp.values(),
      key=lambda r: (str(r.get("fecha_deteccion", "")), int(r.get("etapa_max", 1))),
  )
  for r in regs_ord:
    f_str = str(r.get("fecha_deteccion") or ahora_art().strftime("%Y-%m-%d"))[:10]
    f_dt = _parsear_fecha_excel(f_str)
    moneda = str(r.get("ticker") or r.get("symbol", "")[:-4]).upper()
    if not moneda or moneda in EXCLUDED_SYNTHETIC_B:
      continue
    et_max = int(r.get("etapa_max", 1))
    cat = "ROJA" if et_max == 3 else ("AMARILLA" if et_max == 2 else "VERDE")
    p_ini = float(r.get("precio_inicio") or 0.0)
    p_act = float(r.get("precio_actual") or p_ini)
    p_max = float(r.get("precio_max") or max(p_ini, p_act))
    if p_ini <= 0:
      p_ini = p_act if p_act > 0 else p_max
    if p_ini <= 0:
      continue
    if p_max < p_ini:
      p_max = max(p_ini, p_act)

    clave = (f_str, moneda, cat)
    if clave in existentes:
      row_idx = existentes[clave]
      prev_max = float(ws3.cell(row_idx, 14).value or 0.0)
      if p_max > prev_max:
        ws3.cell(row_idx, 14).value = p_max
      if float(ws3.cell(row_idx, 9).value or 0.0) <= 0:
        ws3.cell(row_idx, 9).value = p_ini
      ws3.cell(row_idx, 24).value = r.get("resultado_real", ws3.cell(row_idx, 24).value)
      if cat == "ROJA":
        ws3.cell(row_idx, 25).value = "SÍ ➔ PRE-EXPLOSIÓN (ETAPA VERDE)"
        ws3.cell(row_idx, 34).value = "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)"
    else:
      last_r3 += 1
      row_idx = last_r3
      rep_total_col6[moneda] += 1
      per_s = f_dt.strftime("%Y-%m")
      nom_mes = f"{per_s} • {MESES_ES.get(f_dt.month, '')}"
      conf_s = "SÍ (65.5%)" if r.get("en_confluencia") else "NO"
      est_1d = r.get("estructura_1d", "1d")

      ws3.cell(row_idx, 1, row_idx - 4)
      c_f = ws3.cell(row_idx, 2, f_dt)
      c_f.number_format = "dd/mm/yyyy"
      ws3.cell(row_idx, 3, per_s)
      ws3.cell(row_idx, 4, nom_mes)
      ws3.cell(row_idx, 5, hora_now)
      ws3.cell(row_idx, 6, moneda)
      ws3.cell(row_idx, 7, cat)
      ws3.cell(row_idx, 8, r.get("etiqueta_etapa", "1⭐ VERDE"))
      ws3.cell(row_idx, 9, p_ini)
      ws3.cell(row_idx, 10, round(((p_act - p_ini) / p_ini), 4) if p_act > 0 else 0.0)
      ws3.cell(row_idx, 11, 1.0)
      ws3.cell(row_idx, 12, 50.0)
      ws3.cell(row_idx, 13, "LATERAL")
      ws3.cell(row_idx, 14, p_max)
      ws3.cell(row_idx, 15, f"=IF(I{row_idx}>0,(N{row_idx}-I{row_idx})/I{row_idx},0)")
      ws3.cell(row_idx, 16, float(r.get("max_dd_pct") or 0.0) / 100.0)
      ws3.cell(row_idx, 17, 0.0)
      ws3.cell(row_idx, 18, "SUBIÓ PRIMERO" if p_max > p_ini else "LATERAL")
      ws3.cell(row_idx, 19, 0.0)
      ws3.cell(row_idx, 20, 0.0)
      ws3.cell(row_idx, 21, est_1d)
      ws3.cell(row_idx, 22, r.get("fib_tag", "Fib N/D"))
      ws3.cell(row_idx, 23, float(r.get("rsi_1h") or 50.0))
      ws3.cell(row_idx, 24, r.get("resultado_real", "EN_MADURACION (<=3d)"))
      ws3.cell(row_idx, 25, "SÍ ➔ PRE-EXPLOSIÓN (ETAPA VERDE)" if cat == "ROJA" else "NO")
      ws3.cell(row_idx, 26, "NO")
      ws3.cell(row_idx, 27, r.get("origen_dato", "Bot Cazador Táctico"))
      ws3.cell(row_idx, 35, conf_s)
      ws3.cell(row_idx, 37, _ventana_tiempo_similitud(et_max, est_1d))
      existentes[clave] = row_idx

  max_r_dyn = last_r3 + 600
  for ws in wb.worksheets:
    for r_i in range(1, min(ws.max_row, 80) + 1):
      for c_i in range(1, min(ws.max_column, 38) + 1):
        v = ws.cell(r_i, c_i).value
        if isinstance(v, str) and v.startswith("=") and "3_REGISTRO_MAESTRO" in v:
          ws.cell(r_i, c_i).value = re.sub(
              r"('3_REGISTRO_MAESTRO'!\$?[A-Z]+\$)(\d+)",
              lambda m: f"{m.group(1)}{max_r_dyn}" if int(m.group(2)) > 100 else m.group(0),
              v,
          )

  for r_f in range(5, last_r3 + 1):
    mon_f = str(ws3.cell(r_f, 6).value or "").strip().upper()
    cat_f = str(ws3.cell(r_f, 7).value or "").strip().upper()
    if mon_f and not ws3.cell(r_f, 28).value:
      rep_m = max(1, rep_total_col6.get(mon_f, 1))
      ws3.cell(r_f, 28, f'=IF(G{r_f}="","",IF(OR(ISNUMBER(SEARCH("INVALIDADA",X{r_f})),AND(ISNUMBER(P{r_f}),P{r_f}<=-0.07),AND(ISNUMBER(J{r_f}),J{r_f}<=-0.04,R{r_f}="CAYÓ PRIMERO")),"CAIDA_LIBRE","OK"))')
      ws3.cell(r_f, 29, f'=IF(G{r_f}="","",IF(AB{r_f}="CAIDA_LIBRE","FALSO_VERDE_CAIDA",IF(AND(G{r_f}="VERDE",R{r_f}="CAYÓ PRIMERO",ISNUMBER(P{r_f}),P{r_f}<=-0.035),"FALSO_VERDE_CAE_1RO",IF(AND(G{r_f}="VERDE",R{r_f}="LATERAL",AND(ISNUMBER(O{r_f}),O{r_f}<0.04)),"FALSO_VERDE_LATERAL","NO_FALSO_VERDE"))))')
      ws3.cell(r_f, 30, f'=IF(F{r_f}="","",COUNTIF($F$5:$F${max_r_dyn},F{r_f}))')
      ws3.cell(r_f, 31, f'=IF(F{r_f}="","",IF(AD{r_f}>=3,"SI (>=3)","NO (<3)"))')
      ws3.cell(r_f, 32, f'=IF(F{r_f}="","",IF(COUNTIFS($F$5:$F${max_r_dyn},F{r_f},$G$5:$G${max_r_dyn},"ROJA")>=1,"SI (🟢->🟡->🔴)",IF(COUNTIFS($F$5:$F${max_r_dyn},F{r_f},$G$5:$G${max_r_dyn},"AMARILLA")>=1,"PARCIAL (🟢->🟡)","NO (SOLO VERDE)")))')
      ws3.cell(r_f, 33, f'=IF(G{r_f}="","",IF(G{r_f}<>"VERDE","OTRA_ETAPA ("&G{r_f}&")",IF(OR(AB{r_f}="CAIDA_LIBRE",AC{r_f}<>"NO_FALSO_VERDE"),"FALSO_VERDE / DESCARTAR",IF(R{r_f}="SUBIÓ PRIMERO","POTENCIAL_SUBIDA (ALTA)","POTENCIAL_SUBIDA (MEDIO)"))))')
      if cat_f == "ROJA":
        ws3.cell(r_f, 34, "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)")
        ws3.cell(r_f, 36, f"Graduada ROJA (3⭐⭐⭐) ➔ Pasa a Pre-Explosión Etapa Verde | Rep {rep_m}")
      else:
        ws3.cell(r_f, 34, f'=IF(G{r_f}="","",IF(G{r_f}<>"VERDE","NO_APLICA_ETAPA",IF(LEFT(AG{r_f},11)="FALSO_VERDE","DESCARTADA_MALEZA",IF(AND(AD{r_f}>=3,LEFT(AF{r_f},2)="SI"),"✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)","RETENER_EN_CAZADOR"))))')
        ws3.cell(r_f, 36, f'=IF(G{r_f}="","",IF(G{r_f}<>"VERDE","Etapa "&G{r_f}&" en embudo interno Cazador",IF(AH{r_f}="DESCARTADA_MALEZA","Bloqueada: "&AC{r_f},IF(AH{r_f}="RETENER_EN_CAZADOR","Potencial limpio pero falta Recurrencia >=3 o confirmación ROJA","Cumple Ley 1 completa (Potencial + Rep>=3 + Escalada ROJA 69.8% conv.) -> Pasar a Pre-Explosión"))))')

  if "8_AUDITORIA_ESCAPADAS" in wb.sheetnames:
    ws8 = wb["8_AUDITORIA_ESCAPADAS"]
    ws8["A2"] = "Señales validadas SPOT PURO con ganancia positiva real (> +0.5% hasta +400%) sin distorsiones."
    for r_cl8 in range(5, ws8.max_row + 1):
      for c_cl8 in range(1, 8):
        c8 = ws8.cell(r_cl8, c_cl8)
        c8.value = None
        c8.fill = PatternFill(fill_type=None)
        c8.border = Border()

    escapadas = []
    for r in regs_ord:
      p_i = float(r.get("precio_inicio") or 0.0)
      p_m = max(p_i, float(r.get("precio_max") or p_i))
      if p_i <= 0:
        continue
      g_pct = (p_m - p_i) / p_i
      if g_pct > 0.005:
        escapadas.append((str(r.get("fecha_deteccion") or "")[:10], g_pct, r, p_i, p_m))

    escapadas.sort(key=lambda x: (x[0], x[1]), reverse=True)
    for idx, (f_det, g_pct, r, p_i, p_m) in enumerate(escapadas[:150], 5):
      for ci, v in enumerate([
          str(r.get("ticker") or ""),
          f_det,
          p_i,
          p_m,
          g_pct,
          "SÍ" if r.get("en_confluencia") else "NO",
          str(r.get("resultado_real") or ""),
      ], 1):
        c = ws8.cell(idx, ci, v)
        c.border = BORDER
        if ci in (3, 4):
          c.number_format = "$#,##0.000000"
        elif ci == 5:
          c.number_format = "+0.00%;-0.00%;0.00%"

  _actualizar_ranking_monedas_hoja_4(wb, ws3, last_r3)
  _actualizar_graduadas_en_hojas_7_y_10(wb, grupos, mapa_mkt or {}, hoy_dt)
  _actualizar_registro_diario_hoja_9(wb, ws3, last_r3, grupos, hoy_dt)
  nuevas_bitacora = _sincronizar_ganadoras_en_hoja_11(wb, hoy_dt)
  _actualizar_grillas_diarias_12_13_14(wb, ws3, last_r3)

  wb.calculation.calcMode = "auto"
  wb.calculation.fullCalcOnLoad = True

  tmp_xls = f"{EXCEL_TACTICO_FILE}.tmp.xlsx"
  wb.save(tmp_xls)
  wb.close()
  del wb
  gc.collect()
  os.replace(tmp_xls, EXCEL_TACTICO_FILE)

  print(
      f"✅ [+{time.time()-t0:.1f}s] Excel Maestro V6 actualizado ({last_r3 - 4} señales | "
      f"+{nuevas_bitacora} ganadoras SPOT en Bitácora | hojas 12/13/14 al día): {EXCEL_TACTICO_FILE}"
  )


# ==============================================================================
# ENVÍO A TELEGRAM (ESTRICTO ANTI-GENERAL + DEDUPLICACIÓN EXCEL)
# ==============================================================================
def _hash_archivo_sha256(ruta: str) -> str:
  h = hashlib.sha256()
  with open(ruta, "rb") as f:
    for bloque in iter(lambda: f.read(65536), b""):
      h.update(bloque)
  return h.hexdigest()


def _tg_post(endpoint, data=None, files=None):
  if not TELEGRAM_BOT_TOKEN:
    print("❌ TELEGRAM_BOT_TOKEN vacío: omitiendo envío a Telegram.")
    return False
  topic_num = int(TELEGRAM_TOPIC_ID) if str(TELEGRAM_TOPIC_ID).isdigit() else 0
  if topic_num <= 1:
    print(f"🛑 Bloqueado envío a General: TOPIC_ID inválido ({TELEGRAM_TOPIC_ID!r}).")
    return False

  url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/{endpoint}"
  payload = dict(data or {})
  payload["chat_id"] = TELEGRAM_CHAT_ID
  payload["message_thread_id"] = topic_num
  try:
    r = requests.post(url, data=payload, files=files, timeout=20)
    if r.status_code == 200 and r.json().get("ok"):
      print(f"📨 Telegram OK ({endpoint} -> topic {topic_num})")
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
      f"🔥 <b>CAZADOR TÁCTICO • 6 LEYES IA (MAESTRO V6 • SPOT PURO)</b>\n"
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
      ("🔴 ROJO (3⭐⭐⭐ CERTIFICADO ➔ PRE-EXP VERDE)", grupos.get("ROJO", []), "🔴", "ROJO_CERTIFICADO"),
      ("🟡 AMARILLO (2⭐⭐ ESCALANDO)", grupos.get("AMARILLO", []), "🟡", "AMARILLO_ESCALADA"),
      ("🟢 VERDE TOP (1⭐ RADAR)", grupos.get("VERDE", []), "🟢", "VERDE_RADAR"),
  ]:
    if items:
      bloque = [f"\n<b>{titulo}</b>"]
      for it in items[:9]:
        bloque.append(_formatear_bloque_moneda(it, em, et_lbl))
      secciones.append("\n".join(bloque))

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
    sha_actual = _hash_archivo_sha256(EXCEL_TACTICO_FILE)
    if historial.get("ultimo_excel_sha256") == sha_actual:
      print("⏭️ Excel V6 sin cambios respecto al último envío: omitiendo sendDocument.")
      return
    with open(EXCEL_TACTICO_FILE, "rb") as f_xls:
      if _tg_post(
          "sendDocument",
          {
              "caption": (
                  f"📊 <b>Excel Maestro Cazador Táctico V6</b> ({ahora_art().strftime('%Y-%m-%d')})\n"
                  f"Señales auditadas: <b>{reporte_ia.get('total_senales_historicas', 0)}</b> | "
                  f"Tasa +6%: <b>{reporte_ia.get('tasa_exito_6pct', 0.0):.1f}%</b>"
              ),
              "parse_mode": "HTML",
          },
          files={"document": f_xls},
      ):
        historial["ultimo_excel_sha256"] = sha_actual
        historial["ultimo_envio_excel"] = ahora_art().strftime("%Y-%m-%d %H:%M")
        guardar_historial(historial)


def main():
  t0 = time.time()
  print(f"🚀 Iniciando Cazador Táctico IA ({ahora_art().strftime('%Y-%m-%d %H:%M:%S ART')})...")
  activos, tickers = obtener_datos_binance()
  print(f"📡 [+{time.time()-t0:.1f}s] Binance Spot: {len(activos)} pares USDT | {len(tickers)} tickers")
  if not activos or not tickers:
    print("❌ Sin datos válidos de Binance.")
    sys.exit(1)

  rep_excel, mapa_v6_conf = cargar_contexto_excel_v6()
  mapa_pre = cargar_mapa_pre_explosion(mapa_v6_conf)
  historial = cargar_historial()
  grupos, historial, dictamen, alertas, mapa_mkt = ejecutar_posta_colores(
      tickers, activos, historial, mapa_pre, rep_excel, t0=t0
  )
  hist_comp = actualizar_historial_completo_tactico(
      historial, mapa_mkt, mapa_pre, grupos
  )
  reporte_ia = ejecutar_asistente_ia_tactico(hist_comp, grupos)
  _guardar_json_atomico(REPORTE_IA_TACTICO_FILE, reporte_ia)

  actualizar_excel_tactico(hist_comp, grupos, reporte_ia, mapa_mkt, t0=t0)
  enviar_reporte_telegram_tactico(grupos, dictamen, alertas, reporte_ia, historial)
  print(f"✅ Finalizado en {time.time() - t0:.1f}s")


if __name__ == "__main__":
  main()
