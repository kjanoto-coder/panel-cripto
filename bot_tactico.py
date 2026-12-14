import copy
import html
import json
import os
import random
import re
import subprocess
import sys
import time
from collections import Counter
from datetime import date, datetime, timedelta, timezone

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
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
  from google import genai
except Exception:
  genai = None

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

GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()
BASE_URL_NETLIFY = "https://gregarious-frangollo-0346c5.netlify.app"

HISTORIAL_FILE = "historial_perlas.json"
HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
MAESTRO_BASE_FILE = "CAZADOR_TACTICO_MAESTRO_UNIFICADO.xlsx"
PRECISION_V3_FILE = "CAZADOR_TACTICO_PRECISION_V3.xlsx"
EXCEL_TACTICO_FILE = "HISTORICO_CAZADOR_TACTICO.xlsx"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"

DIAS_SEGUIMIENTO = 25
MODELOS_GEMINI_TACTICO = ["gemini-2.5-flash", "gemini-2.5-flash-lite"]

# ==============================================================================
# BENCHMARKS OFICIALES DE CONVERSIÓN A GANADORA (AUDITORÍA HISTÓRICA)
# ==============================================================================
BENCHMARK_CONVERSION = {
    "RECURRENCIA_3_MAS_ESCALADA": 69.8,
    "ESCALADA_COLOR_SI": 67.2,
    "CONFLUENCIA_CAZADOR_PRE": 65.5,
    "SOLO_PRE_EXPLOSION": 47.3,
    "VERDE_INICIAL_TODAS": 43.2,
    "SIN_ESCALADA_NO": 20.6,
    "APARICION_SOLA_1": 6.5,
}

# ==============================================================================
# PARÁMETROS OFICIALES DE LAS 6 LEYES (MEJORA QUIRÚRGICA HACIA 98% CAPTURA)
# ==============================================================================
LEYES_CONFIG = {
    "CAIDA_24H_MAX_PCT": -6.5,
    "DD_MAX_VERDE_PCT": -4.5,
    "DD_INVALIDACION_PCT": -9.5,
    "SUBIDA_MIN_LATERAL_PCT": 3.5,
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


# ==============================================================================
# MOTOR DE CLASIFICACIÓN POR CONVERSIÓN HISTÓRICA (FILTRO DE PRIORIDAD)
# ==============================================================================
def evaluar_senal_prioridad(
    apariciones: int,
    escalada_color: bool,
    confluencia_cazador: bool,
    solo_pre_explosion: bool = False,
    es_verde_limpio: bool = False,
    ganadora_previa_30d: bool = False,
) -> dict:
  rep = max(1, int(apariciones or 1))

  if rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] and escalada_color:
    return {
        "accion": "PRIORIDAD_MAXIMA",
        "prioridad_rank": 7 if ganadora_previa_30d else 6,
        "probabilidad_est": BENCHMARK_CONVERSION["RECURRENCIA_3_MAS_ESCALADA"],
        "motivo": (
            "Recurrencia >=3 + Escalada"
            f" ({BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}%)"
            + (" [Ganadora Hist.]" if ganadora_previa_30d else "")
        ),
    }

  if escalada_color:
    return {
        "accion": "OPERAR_ESCALADA",
        "prioridad_rank": 6 if ganadora_previa_30d else 5,
        "probabilidad_est": BENCHMARK_CONVERSION["ESCALADA_COLOR_SI"],
        "motivo": (
            f"Escalada Color SÍ ({BENCHMARK_CONVERSION['ESCALADA_COLOR_SI']}%)"
            + (" [Ganadora Hist.]" if ganadora_previa_30d else "")
        ),
    }

  if confluencia_cazador or ganadora_previa_30d:
    return {
        "accion": "OPERAR_CONFLUENCIA",
        "prioridad_rank": 4,
        "probabilidad_est": BENCHMARK_CONVERSION["CONFLUENCIA_CAZADOR_PRE"],
        "motivo": (
            "Confluencia / Ganadora Previa"
            f" ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)"
        ),
    }

  if solo_pre_explosion and rep > 1:
    return {
        "accion": "OBSERVAR_PRE_EXPLOSION",
        "prioridad_rank": 3,
        "probabilidad_est": BENCHMARK_CONVERSION["SOLO_PRE_EXPLOSION"],
        "motivo": (
            f"Solo Pre-Explosión ({BENCHMARK_CONVERSION['SOLO_PRE_EXPLOSION']}%)"
        ),
    }

  if es_verde_limpio and rep >= 2:
    return {
        "accion": "OBSERVAR_VERDE_BASE",
        "prioridad_rank": 2,
        "probabilidad_est": BENCHMARK_CONVERSION["VERDE_INICIAL_TODAS"],
        "motivo": (
            f"Verde Limpio Rep {rep}"
            f" ({BENCHMARK_CONVERSION['VERDE_INICIAL_TODAS']}%)"
        ),
    }

  if rep == 1:
    return {
        "accion": "DESCARTAR_BAJA_CONV",
        "prioridad_rank": 0,
        "probabilidad_est": BENCHMARK_CONVERSION["APARICION_SOLA_1"],
        "motivo": (
            f"1 Aparición Sola ({BENCHMARK_CONVERSION['APARICION_SOLA_1']}%)"
        ),
    }

  return {
      "accion": "DESCARTAR_BAJA_CONV",
      "prioridad_rank": 1,
      "probabilidad_est": BENCHMARK_CONVERSION["SIN_ESCALADA_NO"],
      "motivo": (
          f"Sin Escalada NO ({BENCHMARK_CONVERSION['SIN_ESCALADA_NO']}%)"
      ),
  }


# ==============================================================================
# CONFLUENCIA BIDIRECCIONAL CON PRE-EXPLOSIÓN Y 7_SEGUIMIENTO_GRADUADAS_30D
# ==============================================================================
def cargar_mapa_pre_explosion():
  mapa_pre = {}
  if os.path.exists(HISTORIAL_GANADORAS_FILE):
    try:
      with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
        dg = json.load(f)
      if isinstance(dg, dict):
        for sym, info in (dg.get("registro_verdes") or {}).items():
          tk = (
              str(
                  info.get("ticker")
                  or (sym[:-4] if sym.endswith("USDT") else sym)
              )
              .strip()
              .upper()
          )
          if not tk or re.match(r"^\d+(\.\d+)?$", tk):
            continue
          origen = str(info.get("origen") or "").upper()
          estado = str(info.get("estado") or "").upper()
          es_oro = bool(info.get("es_oro", False))
          mapa_pre[tk] = {
              "en_pre_explosion": True,
              "es_oro": es_oro,
              "origen": origen or "PRE_EXPLOSION",
              "estado": estado or "PENDIENTE",
              "fecha_verde": str(info.get("fecha_verde") or "")[:10],
              "subida_real_pct": float(info.get("subida_real_pct") or 0.0),
              "ganadora_30d": True,
          }

        for fecha_d, lista_d in (dg.get("dias") or {}).items():
          if not isinstance(lista_d, list):
            continue
          for item in lista_d:
            tk = (
                str(item.get("ticker") or item.get("base") or "")
                .strip()
                .upper()
            )
            if not tk or re.match(r"^\d+(\.\d+)?$", tk):
              continue
            prev = mapa_pre.get(tk, {})
            mapa_pre[tk] = {
                "en_pre_explosion": True,
                "es_oro": prev.get("es_oro", False)
                or bool(item.get("es_oro", False)),
                "origen": prev.get("origen") or "PRE_EXPLOSION_DIARIO",
                "estado": prev.get("estado") or "ACTIVA",
                "fecha_verde": prev.get("fecha_verde") or str(fecha_d)[:10],
                "subida_real_pct": max(
                    prev.get("subida_real_pct", 0.0),
                    float(item.get("subida_real_pct") or 0.0),
                ),
                "ganadora_30d": True,
            }
    except Exception as e:
      print(f"⚠️ Error leyendo confluencia Pre-Explosión: {e}")

  for candidate in [EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE, PRECISION_V3_FILE]:
    if candidate and os.path.exists(candidate):
      try:
        wb = openpyxl.load_workbook(candidate, data_only=True)
        if "7_SEGUIMIENTO_GRADUADAS_30D" in wb.sheetnames:
          ws7 = wb["7_SEGUIMIENTO_GRADUADAS_30D"]
          for r in range(2, ws7.max_row + 1):
            for c in range(1, min(10, ws7.max_column + 1)):
              val = str(ws7.cell(r, c).value or "").strip().upper()
              if (
                  re.match(r"^[A-Z0-9]{2,12}(USDT)?$", val)
                  and val not in EXCL_RADAR
              ):
                tk = val[:-4] if val.endswith("USDT") else val
                if tk and tk not in EXCL_RADAR:
                  prev = mapa_pre.get(tk, {})
                  prev["en_pre_explosion"] = True
                  prev["ganadora_30d"] = True
                  mapa_pre[tk] = prev
      except Exception:
        pass
      break

  return mapa_pre


# ==============================================================================
# GESTIÓN DE ESTADO Y MEMORIA HISTÓRICA
# ==============================================================================
def cargar_historial():
  hoy = ahora_art().strftime("%Y-%m-%d")
  base = {
      "fecha": hoy,
      "mencionadas": {},
      "resumen_dia": [],
      "resumen_enviado_hoy": False,
      "ultimo_envio_excel": "",
      "posta": {},
      "graduadas_pre_explosion": {},
      "verdes_hoy": [],
      "oro_hoy": [],
      "historial_completo": {},
  }
  if os.path.exists(HISTORIAL_FILE):
    try:
      with open(HISTORIAL_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

      base["ultimo_envio_excel"] = data.get("ultimo_envio_excel", "")
      hist_comp = data.get("historial_completo")
      base["historial_completo"] = (
          hist_comp if isinstance(hist_comp, dict) else {}
      )

      raw_posta = (
          data.get("posta")
          or data.get("secuencia")
          or data.get("seguimiento_verde")
          or {}
      )
      posta_limpia = {}
      for sym, info in raw_posta.items():
        base_sym = sym[:-4] if sym.endswith("USDT") else sym
        if base_sym in EXCL_RADAR:
          continue
        try:
          f_det = datetime.strptime(
              info.get("fecha_iso", hoy), "%Y-%m-%d"
          ).date()
          dias_activa = (ahora_art().date() - f_det).days
          etapa = int(
              info.get("etapa", info.get("paso", info.get("estrellas", 1)))
          )
          max_dias = 10 if etapa == 3 else LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"]
          if dias_activa <= max_dias:
            p_ini = float(
                info.get("precio_inicio", info.get("precio_deteccion", 0.0))
            )
            if p_ini > 0 and etapa >= 1:
              info["precio_inicio"] = p_ini
              info["etapa"] = min(3, etapa)
              info["paso"] = info["etapa"]
              info["estrellas"] = info["etapa"]
              info["dias_activa"] = dias_activa
              posta_limpia[sym] = info
        except Exception:
          continue
      base["posta"] = posta_limpia

      grad_limpia = {}
      for sym, info in data.get("graduadas_pre_explosion", {}).items():
        try:
          f_det = datetime.strptime(
              info.get("fecha_iso", hoy), "%Y-%m-%d"
          ).date()
          if (ahora_art().date() - f_det).days <= LEYES_CONFIG[
              "VENTANA_VERDE_MAX_DIAS"
          ]:
            grad_limpia[sym] = info
        except Exception:
          continue
      base["graduadas_pre_explosion"] = grad_limpia

      if data.get("fecha") == hoy:
        base["mencionadas"] = data.get("mencionadas", {})
        base["resumen_dia"] = data.get("resumen_dia", [])
        base["resumen_enviado_hoy"] = data.get("resumen_enviado_hoy", False)
        base["verdes_hoy"] = data.get("verdes_hoy", [])
        base["oro_hoy"] = data.get("oro_hoy", [])
    except Exception as e:
      print(f"⚠️ Error cargando {HISTORIAL_FILE}: {e}")
  return base


def guardar_historial(historial):
  try:
    with open(HISTORIAL_FILE, "w", encoding="utf-8") as f:
      json.dump(historial, f, ensure_ascii=False, indent=2)
  except Exception as e:
    print(f"⚠️ Error guardando historial: {e}")


# ==============================================================================
# MOTOR DE LAS 6 LEYES EN TIEMPO REAL (LEYES 1 A 6 + CONFLUENCIA + REPESCA)
# ==============================================================================
def evaluar_salud_entrada_verde(mkt, tec, stats_rep=None):
  st = stats_rep or {}
  es_prioritaria = bool(
      st.get("en_confluencia")
      or st.get("ganadora_30d")
      or st.get("rep_efectiva", 1) >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]
  )

  chg_24h = float(mkt.get("cambio_f", 0.0))
  piso_24h = LEYES_CONFIG["CAIDA_24H_MAX_PCT"] - (2.0 if es_prioritaria else 0.0)
  if chg_24h <= piso_24h:
    return False, "CAIDA_LIBRE_24H"

  if (
      tec.get("var_1h", 0.0) <= -4.2
      and tec.get("var_15m", 0.0) < -0.8
      and not es_prioritaria
  ):
    return False, "RETROCESO_ABIERTO_1H"

  if (
      "Acumulando Base" in str(tec.get("ema_estado", ""))
      and tec.get("var_1h", 0.0) <= -2.8
      and not es_prioritaria
  ):
    return False, "DEBAJO_EMA7_SIN_PISO"

  if (
      tec.get("dist_min_pct", 0.0) < LEYES_CONFIG["DIST_MIN_1D_MIN_PCT"]
      and not es_prioritaria
  ):
    return False, "PEGADA_A_MINIMO_SIN_REBOTE"

  max_rango = (
      LEYES_CONFIG["POS_RANGO_1D_MAX_REINCIDENTE"]
      if es_prioritaria
      else LEYES_CONFIG["POS_RANGO_1D_MAX_VERDE"]
  )
  if tec.get("pos_rango_pct", 50.0) > max_rango:
    return False, "EXTENDIDA_TECHO_1D"

  return True, "POTENCIAL_SUBIDA_LIMPIO"


def obtener_stats_recurrencia_coin(
    hist_comp,
    ticker,
    fecha_hoy_iso=None,
    mapa_pre=None,
    escalada_activa=False,
    es_verde_limpio=False,
):
  t_up = str(ticker).strip().upper()
  total_rep = 0
  veces_roja = 0
  veces_amarilla = 0
  veces_win = 0
  tiene_invalidation = False
  ya_contada_hoy = False

  for reg in (hist_comp or {}).values():
    tk = str(reg.get("ticker") or "").strip().upper()
    if tk != t_up:
      continue
    total_rep += 1
    if (
        fecha_hoy_iso
        and str(reg.get("fecha_deteccion", ""))[:10] == fecha_hoy_iso
    ):
      ya_contada_hoy = True

    et = int(reg.get("etapa_max", 1))
    et_lbl = str(reg.get("etiqueta_etapa", "")).upper()
    if et == 3 or "ROJ" in et_lbl:
      veces_roja += 1
    elif et == 2 or "AMAR" in et_lbl:
      veces_amarilla += 1

    res = str(reg.get("resultado_real") or "").upper()
    max_dd = float(reg.get("max_dd_pct") or 0.0)
    max_g = float(reg.get("max_gain_pct") or 0.0)
    if "INVALIDADA" in res or max_dd <= LEYES_CONFIG["DD_INVALIDACION_PCT"]:
      tiene_invalidation = True
    if "REBOTE_EXITOSO" in res or "GANADORA" in res or max_g >= 8.0:
      veces_win += 1

  rep_efectiva = total_rep if ya_contada_hoy else (total_rep + 1)
  escalo_color = bool(
      escalada_activa or veces_amarilla >= 1 or veces_roja >= 1
  )
  escalo_roja = veces_roja >= 1
  info_pre = (mapa_pre or {}).get(t_up, {})
  en_confluencia = bool(info_pre.get("en_pre_explosion", False))
  ganadora_30d = bool(info_pre.get("ganadora_30d", False))
  solo_pre = bool(en_confluencia and total_rep == 0)

  eval_prio = evaluar_senal_prioridad(
      apariciones=rep_efectiva,
      escalada_color=escalo_color,
      confluencia_cazador=en_confluencia,
      solo_pre_explosion=solo_pre,
      es_verde_limpio=es_verde_limpio,
      ganadora_previa_30d=ganadora_30d,
  )

  return {
      "total_rep": total_rep,
      "rep_efectiva": rep_efectiva,
      "veces_roja": veces_roja,
      "veces_amarilla": veces_amarilla,
      "veces_win": veces_win,
      "escalo_color": escalo_color,
      "escalo_roja": escalo_roja,
      "en_confluencia": en_confluencia,
      "ganadora_30d": ganadora_30d,
      "es_oro_pre": bool(info_pre.get("es_oro", False)),
      "tiene_invalidation": tiene_invalidation,
      "prob_historica_segmento": eval_prio["probabilidad_est"],
      "accion_prioridad": eval_prio["accion"],
      "prioridad_rank": eval_prio["prioridad_rank"],
      "motivo_prioridad": eval_prio["motivo"],
  }


def calcular_score_similitud_ley6(
    tec, stats_rep, dias_activa=0, escalo_activa=False
):
  score = 0.0
  rep = stats_rep.get("rep_efectiva", 1)
  escalo = escalo_activa or stats_rep.get("escalo_color", False)
  escalo_roja = escalo_activa or stats_rep.get("escalo_roja", False)
  en_confluencia = stats_rep.get("en_confluencia", False)
  ganadora_30d = stats_rep.get("ganadora_30d", False)
  wins = stats_rep.get("veces_win", 0)

  score += min(rep, 5) * 4.0
  if rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]:
    score += 6.0

  if escalo_roja:
    score += 24.0
  elif escalo:
    score += 16.0

  if en_confluencia:
    score += 12.0
  if ganadora_30d:
    score += 8.0

  score += min(wins, 4) * 3.0

  pr = float(tec.get("pos_rango_pct", 50.0))
  if 15.0 <= pr <= 62.0:
    score += 16.0
  elif pr < 15.0:
    score += 9.0
  elif pr <= 78.0:
    score += 8.0

  if tec.get("vol_surge", 1.0) >= 1.15:
    score += 5.0
  if 40.0 <= tec.get("rsi_1h", 50.0) <= 70.0:
    score += 5.0

  if dias_activa > LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"]:
    score -= 35.0

  return round(max(0.0, min(100.0, score)), 1)


def clasificar_modo_operativo_leyes(
    etapa, tec, stats_rep, info_posta=None, hoy_date=None
):
  info_posta = info_posta or {}
  hoy_date = hoy_date or ahora_art().date()
  rep = stats_rep.get("rep_efectiva", 1)
  escalo = stats_rep.get("escalo_color", False) or (etapa >= 2)
  en_conf = stats_rep.get("en_confluencia", False)
  pr = float(tec.get("pos_rango_pct", 50.0))

  try:
    f_ini = datetime.strptime(
        info_posta.get("fecha_iso", hoy_date.strftime("%Y-%m-%d")), "%Y-%m-%d"
    ).date()
    dias_mad = max(0, (hoy_date - f_ini).days)
  except Exception:
    dias_mad = 0

  if dias_mad > LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"] and etapa < 3:
    return "ROTAR_CAPITAL_LEY5", dias_mad

  if etapa == 3:
    cumple_ley3 = (
        (rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf)
        and escalo
        and (
            LEYES_CONFIG["POS_RANGO_MIN_ROJO"]
            <= pr
            <= LEYES_CONFIG["POS_RANGO_MAX_ROJO"]
            or en_conf
        )
        and info_posta.get("certificada_etapa1", False)
    )
    if cumple_ley3:
      return (
          "MODO_2_ROJO_CONFLUENCIA" if en_conf else "MODO_2_ROJO_COMPRIMIDO",
          dias_mad,
      )
    return "ROJO_RETENIDO_FILTRO_LEY3", dias_mad

  if etapa == 2:
    try:
      f_chg = datetime.strptime(
          info_posta.get("fecha_cambio_iso", hoy_date.strftime("%Y-%m-%d")),
          "%Y-%m-%d",
      ).date()
      dias_chg = max(0, (hoy_date - f_chg).days)
    except Exception:
      dias_chg = 0
    if dias_chg <= LEYES_CONFIG["VENTANA_AMARILLO_RECIENTE_DIAS"] and (
        rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf
    ):
      return "PRIORIDAD_A_SEMANAL_LEY4", dias_mad
    return "OBSERVACION_AMARILLO", dias_mad

  if en_conf and rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]:
    return "MODO_1_CONFLUENCIA_ELITE", dias_mad
  if (
      rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]
      or en_conf
      or stats_rep.get("veces_win", 0) >= 1
  ):
    return "MODO_1_VERDE_TOP", dias_mad
  return "RADAR_VERDE_ACUMULANDO_REP", dias_mad


def inyectar_rojo_en_auditoria_excel(
    sym, base, p_act, motivo, cumple_ley1=True, rep_hist=1
):
  hoy_iso = ahora_art().strftime("%Y-%m-%d")
  ts_now = ahora_art().strftime("%Y-%m-%d %H:%M")
  data_g = {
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
        data_g = loaded
    except Exception:
      pass

  reg = data_g.setdefault("registro_verdes", {})
  if sym not in reg:
    reg[sym] = {
        "symbol": sym,
        "ticker": base,
        "fecha_verde": hoy_iso,
        "ts_verde": ts_now,
        "precio_verde": float(p_act),
        "es_oro": False,
        "origen": "CAZADOR_TACTICO_ROJO",
        "estado": "PENDIENTE" if cumple_ley1 else "RETENIDA_LEY1",
        "cumple_ley1": bool(cumple_ley1),
        "recurrencia_cazador": int(rep_hist),
        "fecha_ganadora": "",
        "precio_ganadora": 0.0,
        "subida_real_pct": 0.0,
        "subida_24h_dia_pct": 0.0,
        "dias_demora": None,
    }
  else:
    reg[sym]["cumple_ley1"] = bool(cumple_ley1)
    reg[sym]["recurrencia_cazador"] = max(
        int(reg[sym].get("recurrencia_cazador") or 1), int(rep_hist)
    )
    if cumple_ley1 and reg[sym].get("estado") == "RETENIDA_LEY1":
      reg[sym]["estado"] = "PENDIENTE"

  try:
    with open(HISTORIAL_GANADORAS_FILE, "w", encoding="utf-8") as f:
      json.dump(data_g, f, ensure_ascii=False, indent=2)
  except Exception as e:
    print(f"⚠️ Error inyectando en {HISTORIAL_GANADORAS_FILE}: {e}")


# ==============================================================================
# CONEXIÓN BINANCE Y ANÁLISIS TÉCNICO MULTI-TIMEFRAME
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
        activos = {
            s["symbol"]
            for s in r.json().get("symbols", [])
            if s.get("status") == "TRADING"
            and s.get("isSpotTradingAllowed", True)
            and s.get("quoteAsset") == "USDT"
        }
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


def auditar_order_book_tactico(session, symbol):
  for base_url in [
      "https://api.binance.com",
      "https://data-api.binance.vision",
  ]:
    try:
      r = session.get(
          f"{base_url}/api/v3/depth",
          params={"symbol": symbol, "limit": 20},
          timeout=5,
      )
      if r.status_code == 200:
        d = r.json()
        bids, asks = d.get("bids", []), d.get("asks", [])
        if not bids or not asks:
          continue
        b0, a0 = float(bids[0][0]), float(asks[0][0])
        spread = ((a0 - b0) / b0) * 100 if b0 > 0 else 99.0
        vb = sum(float(x[0]) * float(x[1]) for x in bids)
        va = sum(float(x[0]) * float(x[1]) for x in asks)
        ratio = round(vb / va, 2) if va > 0 else 1.0
        return {
            "ok": True,
            "spread_pct": round(spread, 3),
            "ratio_ba": ratio,
            "sano": (spread <= 0.75 and ratio >= 0.60),
        }
    except Exception:
      continue
  return {"ok": False, "spread_pct": 0.1, "ratio_ba": 1.0, "sano": True}


def analizar_historia_y_tecnico(session, symbol):
  for base_url in [
      "https://api.binance.com",
      "https://data-api.binance.vision",
  ]:
    try:
      r1d = session.get(
          f"{base_url}/api/v3/klines",
          params={"symbol": symbol, "interval": "1d", "limit": 150},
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
        vol_1d_base = (
            sum(v1d[-23:-3]) / 20.0 if len(v1d) >= 23 else vol_1d_rec
        )
        vol_1d_ratio = (
            round(vol_1d_rec / vol_1d_base, 2) if vol_1d_base > 0 else 1.0
        )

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

        vela_agotada = (
            var_1h >= 12.5 or pos_rango_pct > LEYES_CONFIG["POS_RANGO_MAX_ROJO"]
        )

        v_rec = sum(float(x[7]) for x in k1h[-2:]) / 2.0
        v_prev = (
            sum(float(x[7]) for x in k1h[-12:-2]) / 10.0
            if len(k1h) >= 12
            else v_rec
        )
        vol_surge = round(v_rec / v_prev, 2) if v_prev > 0 else 1.0

        prob = 24.0
        prob += (
            28
            if vol_surge >= 1.5
            else (20 if vol_surge >= 1.15 else (14 if vol_surge >= 0.90 else 5))
        )
        prob += (
            15
            if vol_1d_ratio >= 1.15
            else (10 if vol_1d_ratio >= 0.85 else 3)
        )
        if cl1h > ema7 > ema21:
          ema_est, prob = "Alcista (P>EMA7>EMA21)", prob + 18
        elif cl1h > ema7:
          ema_est, prob = "Cruce Inicial (>EMA7)", prob + 12
        else:
          ema_est, prob = "Acumulando Base", prob + 8
        prob += (
            12
            if 40.0 <= rsi_1h <= 70.0
            else (8 if 32.0 <= rsi_1h < 40.0 else 3)
        )
        prob += (
            10
            if (var_1h > 0.0 and var_15m >= 0.0)
            else (5 if var_1h >= -1.0 else 1)
        )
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
# CERTIFICADOR IA ETAPA 1 (LEYES 1, 2 Y 3 + CONFLUENCIA)
# ==============================================================================
def certificar_graduacion_ia(session, sym, base, tec, var_seq, stats_rep=None):
  if (
      tec.get("estructura_1d") == "Caída Libre 1d"
      or var_seq < LEYES_CONFIG["DD_MAX_VERDE_PCT"]
  ):
    return False, 30, "Bloqueada Ley 1: Caída libre / retroceso abierto sin piso"

  if tec.get("vela_agotada"):
    return (
        False,
        35,
        "Bloqueada Ley 3: Vela agotada / extendida tras estirón",
    )

  ob = auditar_order_book_tactico(session, sym)
  if not ob.get("sano", True) or not tec.get("fib_sano", True):
    return (
        False,
        45,
        (
            f"Bloqueada por blindaje (OB ratio {ob['ratio_ba']}x,"
            f" {tec.get('fib_tag', '')})"
        ),
    )

  rep_ef = (stats_rep or {}).get("rep_efectiva", 1)
  en_conf = (stats_rep or {}).get("en_confluencia", False)
  blindaje = min(
      98,
      int(
          tec["probabilidad_pct"]
          + (8 if ob["ratio_ba"] >= 1.1 else 0)
          + (5 if rep_ef >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] else 0)
          + (4 if en_conf else 0)
      ),
  )
  conf_lbl = (
      " + Confluencia"
      f" ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)"
      if en_conf
      else ""
  )
  nota_cert = (
      f"Certificada 6 Leyes ({tec.get('fib_tag', '')} | OB {ob['ratio_ba']}x"
      f" | Rep {rep_ef}{conf_lbl})"
  )

  if GEMINI_API_KEY and genai is not None:
    try:
      client = genai.Client(api_key=GEMINI_API_KEY)
      prompt = (
          "Eres el Gestor Certificador IA de Etapa 1 (Cazador Táctico) en"
          " Binance Spot bajo las 6 Leyes de Trading. Benchmark real:"
          f" Rep>=3 + Escalada ="
          f" {BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}% conv. |"
          f" Confluencia = {BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%"
          " conv. Una moneda está a punto de graduarse a ROJO (⭐⭐⭐) para"
          " habilitarse hacia Pre-Explosión / Modo 2. Evalúa si hay"
          " compresión real y liquidez segura (rechaza caída libre, vela"
          f" agotada o FOMO):\nMoneda: {base} | Avance secuencia:"
          f" {var_seq:+.2f}% | Recurrencia: {rep_ef} | Confluencia Pre-Exp:"
          f" {'SI' if en_conf else 'NO'} | Probabilidad:"
          f" {tec['probabilidad_pct']}% | Estructura: {tec['estructura_1d']}"
          f" | Rango 1d: {tec.get('pos_rango_pct', 50)}% |"
          f" {tec.get('fib_tag', '')} | RSI 1h: {tec['rsi_1h']} | Vol 1h:"
          f" x{tec['vol_surge']} | Order Book Bids/Asks: {ob['ratio_ba']}x"
          f" (Spread {ob['spread_pct']}%)\n\nResponde SOLO en JSON válido:"
          ' {"aprobar":true,"blindaje_pct":84,"motivo":"resumen técnico corto'
          ' de 1 línea"}'
      )
      for mod in MODELOS_GEMINI_TACTICO:
        try:
          res = client.models.generate_content(model=mod, contents=prompt)
          if res and res.text:
            raw = res.text.strip()
            if "{" in raw and "}" in raw:
              raw = raw[raw.find("{") : raw.rfind("}") + 1]
            d = json.loads(raw)
            aprobar = bool(d.get("aprobar", True))
            blindaje = int(d.get("blindaje_pct", blindaje))
            if d.get("motivo"):
              nota_cert = str(d["motivo"])[:125]
            return aprobar, blindaje, nota_cert
        except Exception:
          continue
    except Exception:
      pass

  return True, blindaje, nota_cert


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


def gemini_destacar_verdes(candidatos):
  if not candidatos:
    return {}, "Sin monedas limpias en Verde en este ciclo."

  top12 = sorted(
      candidatos,
      key=lambda x: (
          x.get("prioridad_rank", 0),
          x.get("score_ley6", 0),
          x.get("en_confluencia", False),
          x.get("rep_efectiva", 1) >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"],
          x.get("probabilidad_pct", 0),
      ),
      reverse=True,
  )[: LEYES_CONFIG["TOP_IA_PRESELECCION"]]

  defecto = {
      x["base"]: (
          f"Destacada 1⭐ [{x.get('accion_prioridad', 'OBSERVAR')}"
          f" {x.get('prob_historica_segmento', 43.2)}%] ({x['estructura_1d']},"
          f" Rep {x.get('rep_efectiva', 1)}, {x.get('fib_tag', '')}, RSI"
          f" {x['rsi_1h']})."
      )
      for x in top12[:5]
  }
  dictamen = (
      "Filtro Quirúrgico 98% Objetivo: Rep>=3+Escalada"
      f" ({BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}%) | Escalada"
      f" ({BENCHMARK_CONVERSION['ESCALADA_COLOR_SI']}%) | Confluencia"
      f" ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)."
  )

  if not GEMINI_API_KEY or genai is None:
    return defecto, dictamen

  try:
    client = genai.Client(api_key=GEMINI_API_KEY)
    lineas = "\n".join([
        f"- {x['base']}: accion={x.get('accion_prioridad', 'OBSERVAR')},"
        f" convHist={x.get('prob_historica_segmento', 43.2)}%,"
        f" scoreLey6={x.get('score_ley6', 0)}, prob={x['probabilidad_pct']}%,"
        f" rep={x.get('rep_efectiva', 1)},"
        f" confluenciaPreExp={'SI' if x.get('en_confluencia') else 'NO'},"
        f" escaloPrev={'SI' if x.get('escalo_prev') else 'NO'},"
        f" 1d={x['estructura_1d']} ({x.get('fib_tag', '')}),"
        f" vol1d=x{x['vol_1d_ratio']}, vol1h=x{x['vol_surge']},"
        f" 1h={x['var_1h']:+.2f}%, RSI={x['rsi_1h']}"
        for x in top12
    ])
    prompt = (
        "Sos un analista cuantitativo buscando altcoins bajo las 6 Leyes de"
        " Trading Spot. De este Top 12 ya filtrado en VERDE, marcá hasta 5"
        " monedas con mayor similitud con ganadoras históricas (acumulación"
        " en base, sin caída libre, recurrencia >=3 y confluencia"
        f" Pre-Explosión) para iniciar la posta.\nTop 12 Monedas Verdes"
        f" Limpias:\n{lineas}\n\nResponde SOLO JSON válido:"
        ' {"destacadas_verde":[{"symbol":"S1","motivo":"..."}],"dictamen":"..."}'
    )
    for mod in MODELOS_GEMINI_TACTICO:
      try:
        res = client.models.generate_content(model=mod, contents=prompt)
        if res and getattr(res, "text", None):
          raw = res.text.strip()
          if "{" in raw and "}" in raw:
            raw = raw[raw.find("{") : raw.rfind("}") + 1]
          data = json.loads(raw)
          mapa = {x["base"]: x for x in top12}
          picks = {}
          for d in (data.get("destacadas_verde") or [])[:5]:
            s = str(d.get("symbol", "")).strip().upper()
            m = str(d.get("motivo", "")).strip()
            if s in mapa:
              picks[s] = (
                  m or defecto.get(s) or "Destacada por Gemini (1⭐)"
              )[:95]
          for k_f, v_f in defecto.items():
            if len(picks) >= LEYES_CONFIG["TOP_FINAL_VERDE"]:
              break
            if k_f not in picks:
              picks[k_f] = v_f
          if picks:
            return picks, str(data.get("dictamen") or dictamen)[:140]
      except Exception:
        continue
  except Exception as e:
    print(f"⚠️ Fallback Gemini: {e}")
  return defecto, dictamen


def pasa_filtro_amarillo(tec, var_seq):
  return (
      var_seq >= -4.5
      and tec.get("estructura_1d") != "Caída Libre 1d"
      and tec["rsi_1h"] <= 75.0
      and (
          tec["probabilidad_pct"] >= 44
          or tec["vol_surge"] >= 1.05
          or tec["vol_1d_ratio"] >= 1.0
          or tec["var_1h"] >= 0.0
      )
  )


def pasa_filtro_rojo(tec, var_seq, en_confluencia=False, rep_tot=1):
  pr = float(tec.get("pos_rango_pct", 50.0))
  en_rango_comprimido = (
      LEYES_CONFIG["POS_RANGO_MIN_ROJO"]
      <= pr
      <= LEYES_CONFIG["POS_RANGO_MAX_ROJO"]
  ) or en_confluencia
  es_reincidente = rep_tot >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]
  return (
      var_seq >= -2.5
      and tec.get("estructura_1d") != "Caída Libre 1d"
      and not tec.get("vela_agotada", False)
      and (en_rango_comprimido or es_reincidente)
      and tec["rsi_1h"] <= 77.0
      and (
          tec["probabilidad_pct"] >= 56
          or (es_reincidente and tec["probabilidad_pct"] >= 48)
          or (en_confluencia and tec["probabilidad_pct"] >= 50)
      )
      and (
          tec["vol_surge"] >= 1.0
          or tec["vol_1d_ratio"] >= 1.0
          or en_confluencia
          or es_reincidente
      )
  )


# ==============================================================================
# EJECUCIÓN DE LA POSTA DE COLORES (VERDE -> AMARILLO -> ROJO + REPESCA)
# ==============================================================================
def ejecutar_posta_colores(session, tickers, activos, historial, mapa_pre=None):
  mapa_pre = mapa_pre or {}
  menc = historial.get("mencionadas", {})
  for sym in list(menc.keys()):
    menc[sym] -= 1
    if menc[sym] <= 0:
      del menc[sym]

  hist_comp = historial.get("historial_completo", {})
  rep_historica_map = Counter(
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
    if (
        base in EXCL_RADAR
        or not re.match(r"^[A-Z0-9]+$", base)
        or base.endswith("B")
        or any(x in base for x in ["UP", "DOWN", "BULL", "BEAR"])
    ):
      continue
    try:
      p, chg, vol, hi, lo = (
          float(t["lastPrice"]),
          float(t["priceChangePercent"]),
          float(t["quoteVolume"]),
          float(t["highPrice"]),
          float(t["lowPrice"]),
      )
      if p <= 0:
        continue
      b24 = (
          (p / (1.0 + (chg / 100.0)))
          if chg > -99.9
          else float(t.get("openPrice", p))
      )
      pres = (vol / 1_000_000) / max(((hi - lo) / p) * 100, 1.0)
      es_conocida = bool(base in mapa_pre or rep_historica_map.get(base, 0) >= 2)
      it = {
          "symbol": sym,
          "base": base,
          "base_24h_f": b24,
          "precio_f": p,
          "cambio_f": chg,
          "vol_f": vol,
          "high_f": hi,
          "low_f": lo,
          "presion": pres,
          "es_repesca": es_conocida,
      }
      mapa[sym] = it
      filtro_base = (
          0.0000001 <= p < 50.0
          and 250_000 <= vol <= 120_000_000
          and -6.5 <= chg <= 16.0
      )
      filtro_repesca = (
          es_conocida
          and 0.0000001 <= p < 5000.0
          and 50_000 <= vol <= 300_000_000
          and -10.0 <= chg <= 25.0
      )
      if sym not in menc and (filtro_base or filtro_repesca):
        cand.append(it)
    except Exception:
      continue

  posta = historial.get("posta", {})
  grad = historial.get("graduadas_pre_explosion", {})
  verdes_hoy = set(historial.get("verdes_hoy", []))
  hoy_dt = ahora_art().date()
  hoy_iso, hoy_corta = hoy_dt.strftime("%Y-%m-%d"), ahora_art().strftime(
      "%d/%m"
  )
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

    try:
      f_det = datetime.strptime(
          info.get("fecha_iso", hoy_iso), "%Y-%m-%d"
      ).date()
      dias_mad = max(0, (hoy_dt - f_det).days)
    except Exception:
      dias_mad = 0

    etapa_prev = int(info.get("etapa", 1))
    if (
        var_seq <= LEYES_CONFIG["DD_INVALIDACION_PCT"]
        or tec.get("estructura_1d") == "Caída Libre 1d"
        or (etapa_prev == 3 and var_seq >= 22.0)
        or (
            etapa_prev < 3 and dias_mad > LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"]
        )
    ):
      del posta[sym]
      continue

    etapa_nueva = etapa_prev
    motivo_etapa = info.get("motivo", "")
    stats_rep = obtener_stats_recurrencia_coin(
        hist_comp,
        sym[:-4],
        hoy_iso,
        mapa_pre,
        escalada_activa=(etapa_prev >= 2),
        es_verde_limpio=True,
    )
    rep_tot = stats_rep["rep_efectiva"]
    en_conf = stats_rep["en_confluencia"]

    if etapa_prev == 1:
      if pasa_filtro_amarillo(tec, var_seq):
        etapa_nueva = 2
        info["fecha_cambio_iso"] = hoy_iso
        stats_rep = obtener_stats_recurrencia_coin(
            hist_comp,
            sym[:-4],
            hoy_iso,
            mapa_pre,
            escalada_activa=True,
            es_verde_limpio=True,
        )
        rep_tot = stats_rep["rep_efectiva"]
        motivo_etapa = (
            "Pasó filtro Amarillo (2⭐⭐)"
            f" [{stats_rep['accion_prioridad']} {stats_rep['prob_historica_segmento']}%]:"
            f" {var_seq:+.1f}% vs base, Vol 1h x{tec['vol_surge']} |"
            f" {tec.get('fib_tag', '')}."
        )
        if not info.get("alerta_a2", False):
          info["alerta_a2"] = True
          alertas.append({
              "base": sym[:-4],
              "etapa": 2,
              "prob": tec["probabilidad_pct"],
              "fecha_corta": info.get("fecha_corta", hoy_corta),
              "p_ini": p_ini,
              "p_act": p_act,
              "var_seq": var_seq,
              "mkt": mkt,
              "tec": tec,
              "motivo": motivo_etapa,
              "rep": rep_tot,
              "en_confluencia": en_conf,
              "accion_prioridad": stats_rep["accion_prioridad"],
              "prob_conv_est": stats_rep["prob_historica_segmento"],
          })
    elif etapa_prev == 2:
      if pasa_filtro_rojo(
          tec, var_seq, en_confluencia=en_conf, rep_tot=rep_tot
      ):
        aprobada_ia, blindaje_e1, nota_e1 = certificar_graduacion_ia(
            session, sym, sym[:-4], tec, var_seq, stats_rep
        )
        if aprobada_ia:
          etapa_nueva = 3
          info["fecha_cambio_iso"] = hoy_iso
          info["certificada_etapa1"] = True
          info["blindaje_etapa1"] = blindaje_e1
          stats_rep = obtener_stats_recurrencia_coin(
              hist_comp,
              sym[:-4],
              hoy_iso,
              mapa_pre,
              escalada_activa=True,
              es_verde_limpio=True,
          )
          rep_tot = stats_rep["rep_efectiva"]
          cumple_pase = (
              rep_tot >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf
          ) and (not stats_rep["tiene_invalidation"])
          info["aprobada_pre_explosion"] = cumple_pase
          etiqueta_pase = (
              "APROBADA_A_PRE_EXPLOSION"
              if cumple_pase
              else f"RETENER_EN_CAZADOR (Rep {rep_tot}/3)"
          )
          motivo_etapa = (
              f"🛡️ Certificada IA ({blindaje_e1}%)"
              f" [{stats_rep['accion_prioridad']} {stats_rep['prob_historica_segmento']}%"
              f" | {etiqueta_pase}]: {nota_e1}"
          )
          if not info.get("alerta_a3", False):
            info["alerta_a3"] = True
            alertas.append({
                "base": sym[:-4],
                "etapa": 3,
                "prob": blindaje_e1,
                "fecha_corta": info.get("fecha_corta", hoy_corta),
                "p_ini": p_ini,
                "p_act": p_act,
                "var_seq": var_seq,
                "mkt": mkt,
                "tec": tec,
                "motivo": motivo_etapa,
                "rep": rep_tot,
                "en_confluencia": en_conf,
                "accion_prioridad": stats_rep["accion_prioridad"],
                "prob_conv_est": stats_rep["prob_historica_segmento"],
            })
        else:
          motivo_etapa = (
              f"⏳ Retenida en Amarillo por Certificador IA: {nota_e1}"
          )

    if etapa_nueva == 3:
      cumple_pase = (
          rep_tot >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf
      ) and (not stats_rep["tiene_invalidation"])
      verdes_hoy.add(sym)
      if cumple_pase:
        grad[sym] = {
            "symbol": sym,
            "base": sym[:-4],
            "estrellas": 3,
            "probabilidad_pct": int(
                info.get("blindaje_etapa1", tec["probabilidad_pct"])
            ),
            "precio_ref": p_act,
            "fecha_iso": hoy_iso,
            "fecha_corta": hoy_corta,
            "origen": "CAZADOR_TACTICO_ROJO",
            "certificada_etapa1": True,
            "cumple_ley1": True,
            "en_confluencia": en_conf,
            "recurrencia_cazador": rep_tot,
            "accion_prioridad": stats_rep["accion_prioridad"],
            "prob_conv_est": stats_rep["prob_historica_segmento"],
            "blindaje_etapa1": int(
                info.get("blindaje_etapa1", tec["probabilidad_pct"])
            ),
        }
        inyectar_rojo_en_auditoria_excel(
            sym,
            sym[:-4],
            p_act,
            motivo_etapa,
            cumple_ley1=cumple_pase,
            rep_hist=rep_tot,
        )

    modo_op, dias_mad = clasificar_modo_operativo_leyes(
        etapa_nueva, tec, stats_rep, info, hoy_dt
    )
    score_l6 = calcular_score_similitud_ley6(
        tec, stats_rep, dias_mad, escalo_activa=(etapa_nueva >= 2)
    )

    info.update({
        "etapa": etapa_nueva,
        "paso": etapa_nueva,
        "estrellas": etapa_nueva,
        "prob_actual": tec["probabilidad_pct"],
        "precio_actual": p_act,
        "var_seq": round(var_seq, 2),
        "motivo": motivo_etapa,
        "tec": tec,
        "rep_efectiva": rep_tot,
        "en_confluencia": en_conf,
        "modo_leyes": modo_op,
        "score_ley6": score_l6,
        "dias_maduracion": dias_mad,
        "accion_prioridad": stats_rep["accion_prioridad"],
        "prioridad_rank": stats_rep["prioridad_rank"],
        "prob_conv_est": stats_rep["prob_historica_segmento"],
    })
    posta[sym] = info

  cand_ord = sorted(
      cand,
      key=lambda x: (x.get("es_repesca", False), x["presion"]),
      reverse=True,
  )[:50]
  cand_verdes = []
  for it in cand_ord:
    if it["symbol"] in posta:
      continue
    tec = analizar_historia_y_tecnico(session, it["symbol"])
    if not tec["ok"]:
      continue

    st_rep = obtener_stats_recurrencia_coin(
        hist_comp,
        it["base"],
        hoy_iso,
        mapa_pre,
        escalada_activa=False,
        es_verde_limpio=True,
    )
    es_prio = bool(
        st_rep["en_confluencia"]
        or st_rep["ganadora_30d"]
        or st_rep["rep_efectiva"] >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]
    )
    p_min = 22 if es_prio else 26
    p_max = 76 if es_prio else 70
    if not (p_min <= tec["probabilidad_pct"] <= p_max):
      continue

    sana, motivo_salud = evaluar_salud_entrada_verde(it, tec, st_rep)
    if not sana:
      continue

    if st_rep["tiene_invalidation"] and not st_rep["ganadora_30d"]:
      continue

    score_l6 = calcular_score_similitud_ley6(
        tec, st_rep, dias_activa=0, escalo_activa=False
    )
    it.update(tec)
    it["rep_hist"] = st_rep["total_rep"]
    it["rep_efectiva"] = st_rep["rep_efectiva"]
    it["escalo_prev"] = st_rep["escalo_color"]
    it["en_confluencia"] = st_rep["en_confluencia"]
    it["score_ley6"] = score_l6
    it["motivo_filtro_ley1"] = motivo_salud
    it["accion_prioridad"] = st_rep["accion_prioridad"]
    it["prioridad_rank"] = st_rep["prioridad_rank"]
    it["prob_historica_segmento"] = st_rep["prob_historica_segmento"]
    cand_verdes.append(it)

  picks_1star, dictamen = gemini_destacar_verdes(cand_verdes)

  for it in cand_verdes:
    sym, base = it["symbol"], it["base"]
    if base in picks_1star and sym not in posta:
      if (
          it.get("en_confluencia")
          and it["rep_efectiva"] >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"]
      ):
        modo_ini = "MODO_1_CONFLUENCIA_ELITE"
      elif it["rep_efectiva"] >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or it.get(
          "en_confluencia"
      ):
        modo_ini = "MODO_1_VERDE_TOP"
      else:
        modo_ini = "RADAR_VERDE_ACUMULANDO_REP"

      posta[sym] = {
          "symbol": sym,
          "base": base,
          "fecha_iso": hoy_iso,
          "fecha_cambio_iso": hoy_iso,
          "fecha_corta": hoy_corta,
          "precio_inicio": it["precio_f"],
          "precio_actual": it["precio_f"],
          "prob_inicio": it["probabilidad_pct"],
          "prob_actual": it["probabilidad_pct"],
          "var_seq": 0.0,
          "etapa": 1,
          "paso": 1,
          "estrellas": 1,
          "rep_efectiva": it["rep_efectiva"],
          "en_confluencia": it.get("en_confluencia", False),
          "score_ley6": it["score_ley6"],
          "modo_leyes": modo_ini,
          "accion_prioridad": it.get(
              "accion_prioridad", "OBSERVAR_VERDE_BASE"
          ),
          "prioridad_rank": it.get("prioridad_rank", 2),
          "prob_conv_est": it.get("prob_historica_segmento", 43.2),
          "motivo": picks_1star[base],
          "tec": {
              "var_1h": it["var_1h"],
              "rsi_1h": it["rsi_1h"],
              "ema_estado": it["ema_estado"],
              "vol_surge": it["vol_surge"],
              "estructura_1d": it["estructura_1d"],
              "pos_rango_pct": it["pos_rango_pct"],
              "vol_1d_ratio": it["vol_1d_ratio"],
              "fib_tag": it.get("fib_tag", ""),
          },
          "alerta_a2": False,
          "alerta_a3": False,
      }
      menc[sym] = 2
      if sym not in historial["resumen_dia"]:
        historial["resumen_dia"].append(sym)

  verdes_fmt, amarillas_fmt, rojas_fmt = [], [], []

  cand_verdes.sort(
      key=lambda x: (
          x.get("prioridad_rank", 0),
          x.get("score_ley6", 0),
          x.get("en_confluencia", False),
          x.get("probabilidad_pct", 0),
      ),
      reverse=True,
  )
  for it in cand_verdes[: LEYES_CONFIG["TOP_FINAL_VERDE"]]:
    sym, base = it["symbol"], it["base"]
    en_p1 = sym in posta and int(posta[sym].get("etapa", 1)) == 1
    d_p = posta.get(sym, {})
    tec_p = d_p.get("tec") or {}
    fib_unificado = tec_p.get("fib_tag") or it.get("fib_tag", "")
    verdes_fmt.append({
        "symbol": sym,
        "base": base,
        "estrellas": 1 if en_p1 else 0,
        "probabilidad_pct": it["probabilidad_pct"],
        "score_ley6": it.get("score_ley6", 0),
        "rep_efectiva": int(d_p.get("rep_efectiva", it.get("rep_efectiva", 1))),
        "en_confluencia": it.get("en_confluencia", False),
        "accion_prioridad": d_p.get(
            "accion_prioridad",
            it.get("accion_prioridad", "OBSERVAR_VERDE_BASE"),
        ),
        "prob_conv_est": d_p.get(
            "prob_conv_est", it.get("prob_historica_segmento", 43.2)
        ),
        "modo_leyes": d_p.get(
            "modo_leyes",
            "MODO_1_VERDE_TOP"
            if (it.get("rep_efectiva", 1) >= 3 or it.get("en_confluencia"))
            else "RADAR_VERDE",
        ),
        "precio_inicio": float(d_p.get("precio_inicio", it["precio_f"])),
        "precio_f": it["precio_f"],
        "base_24h_f": it["base_24h_f"],
        "cambio_f": it["cambio_f"],
        "high_f": it["high_f"],
        "low_f": it["low_f"],
        "var_seq": float(d_p.get("var_seq", 0.0)),
        "fecha_corta": d_p.get("fecha_corta", hoy_corta),
        "motivo_ia": d_p.get("motivo", "") if en_p1 else "",
        "var_1h": it["var_1h"],
        "rsi_1h": it["rsi_1h"],
        "vol_surge": it["vol_surge"],
        "estructura_1d": it["estructura_1d"],
        "fib_tag": fib_unificado,
        "color_hex": "#00e676",
    })

  for sym, d in posta.items():
    mkt = mapa.get(sym)
    if not mkt:
      continue
    tec = d.get("tec") or analizar_historia_y_tecnico(session, sym)
    p_ini = float(d.get("precio_inicio", mkt["precio_f"]))
    p_act = float(mkt["precio_f"])
    var_real = ((p_act - p_ini) / p_ini) * 100 if p_ini > 0 else 0.0
    etapa = int(d.get("etapa", 1))
    rep_consistente = int(d.get("rep_efectiva", 1))
    fib_consistente = tec.get("fib_tag", "")

    item_posta = {
        "symbol": sym,
        "base": sym[:-4],
        "estrellas": etapa,
        "probabilidad_pct": int(
            d.get(
                "blindaje_etapa1",
                d.get("prob_actual", tec.get("probabilidad_pct", 50)),
            )
        ),
        "score_ley6": d.get("score_ley6", 50.0),
        "rep_efectiva": rep_consistente,
        "en_confluencia": d.get("en_confluencia", False),
        "accion_prioridad": d.get(
            "accion_prioridad",
            "OPERAR_ESCALADA" if etapa >= 2 else "OBSERVAR_VERDE_BASE",
        ),
        "prob_conv_est": d.get("prob_conv_est", 67.2 if etapa >= 2 else 43.2),
        "modo_leyes": d.get("modo_leyes", ""),
        "precio_inicio": p_ini,
        "precio_f": p_act,
        "base_24h_f": mkt["base_24h_f"],
        "cambio_f": mkt["cambio_f"],
        "high_f": mkt["high_f"],
        "low_f": mkt["low_f"],
        "var_seq": round(var_real, 2),
        "fecha_corta": d.get("fecha_corta", hoy_corta),
        "motivo_ia": d.get("motivo", ""),
        "var_1h": tec.get("var_1h", 0.0),
        "rsi_1h": tec.get("rsi_1h", 50.0),
        "vol_surge": tec.get("vol_surge", 1.0),
        "estructura_1d": tec.get("estructura_1d", "1d"),
        "fib_tag": fib_consistente,
        "color_hex": "#ffd600" if etapa == 2 else "#ff1744",
    }
    if etapa == 2:
      amarillas_fmt.append(item_posta)
    elif etapa == 3:
      rojas_fmt.append(item_posta)

  rojas_fmt.sort(
      key=lambda x: (
          x["modo_leyes"].startswith("MODO_2_ROJO"),
          x.get("prob_conv_est", 0),
          x["probabilidad_pct"],
      ),
      reverse=True,
  )
  amarillas_fmt.sort(
      key=lambda x: (
          x["modo_leyes"] == "PRIORIDAD_A_SEMANAL_LEY4",
          x.get("prob_conv_est", 0),
          x["probabilidad_pct"],
      ),
      reverse=True,
  )

  historial.update({
      "mencionadas": menc,
      "posta": posta,
      "graduadas_pre_explosion": grad,
      "verdes_hoy": sorted(list(verdes_hoy)),
  })
  guardar_historial(historial)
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


# ==============================================================================
# HISTORIAL COMPLETO PERMANENTE + BACKFILL DE RENDIMIENTO REAL (BINANCE KLINES)
# ==============================================================================
def _evaluar_evolucion_historica_binance(
    session, sym, fecha_iso, p_inicio, p_actual_mkt
):
  try:
    dt_ini = datetime.strptime(fecha_iso, "%Y-%m-%d").replace(tzinfo=TZ_ART)
    start_ms = int(dt_ini.timestamp() * 1000)
  except Exception:
    return None

  for base_url in [
      "https://api.binance.com",
      "https://data-api.binance.vision",
  ]:
    try:
      r = session.get(
          f"{base_url}/api/v3/klines",
          params={
              "symbol": sym,
              "interval": "1h",
              "startTime": start_ms,
              "limit": 120,
          },
          timeout=7,
      )
      if r.status_code == 200:
        kl = r.json()
        if not kl or p_inicio <= 0:
          continue
        highs = [float(x[2]) for x in kl]
        lows = [float(x[3]) for x in kl]
        closes = [float(x[4]) for x in kl]

        max_p = max(highs + ([p_actual_mkt] if p_actual_mkt > 0 else []))
        min_p = min(lows + ([p_actual_mkt] if p_actual_mkt > 0 else []))
        max_gain = round(((max_p - p_inicio) / p_inicio) * 100, 2)
        max_dd = round(((min_p - p_inicio) / p_inicio) * 100, 2)

        ret_24h = (
            round(
                ((closes[min(23, len(closes) - 1)] - p_inicio) / p_inicio)
                * 100,
                2,
            )
            if len(closes) >= 12
            else None
        )
        ret_48h = (
            round(
                ((closes[min(47, len(closes) - 1)] - p_inicio) / p_inicio)
                * 100,
                2,
            )
            if len(closes) >= 36
            else None
        )
        ret_72h = (
            round(
                ((closes[min(71, len(closes) - 1)] - p_inicio) / p_inicio)
                * 100,
                2,
            )
            if len(closes) >= 60
            else None
        )

        return {
            "precio_max": round(max_p, 8),
            "precio_min": round(min_p, 8),
            "max_gain_pct": max_gain,
            "max_dd_pct": max_dd,
            "ret_24h_pct": ret_24h,
            "ret_48h_pct": ret_48h,
            "ret_72h_pct": ret_72h,
        }
    except Exception:
      continue
  return None


def _cargar_filas_excel_en_historial(hist_comp):
  base_source = None
  for candidate in [EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE, PRECISION_V3_FILE]:
    if candidate and os.path.exists(candidate):
      base_source = candidate
      break
  if not base_source:
    return

  try:
    wb = openpyxl.load_workbook(base_source, data_only=True)
    if "3_REGISTRO_MAESTRO" in wb.sheetnames:
      ws = wb["3_REGISTRO_MAESTRO"]
      for r in range(5, ws.max_row + 1):
        fec = ws.cell(r, 2).value
        mon = ws.cell(r, 6).value
        if not fec or not mon:
          continue
        origen = str(ws.cell(r, 27).value or "").strip()
        etapa_lbl = str(ws.cell(r, 8).value or "").strip()
        cat = str(ws.cell(r, 7).value or "VERDE").strip().upper()
        if (
            not origen
            and ("MONITOREO" in etapa_lbl.upper())
            and "ROJ" not in cat
        ):
          continue

        fecha_dt = _parsear_fecha_excel(fec)
        fecha = fecha_dt.strftime("%Y-%m-%d")
        moneda = str(mon).strip().upper()
        if not fecha or not moneda or re.match(r"^\d+(\.\d+)?$", moneda):
          continue
        sym = f"{moneda}USDT"
        key = f"{sym}_{fecha}"

        if "ROJ" in cat or "3⭐⭐⭐" in etapa_lbl:
          etapa_max = 3
        elif "AMAR" in cat or "2⭐⭐" in etapa_lbl:
          etapa_max = 2
        else:
          etapa_max = 1

        p_ini = float(ws.cell(r, 9).value or 0.0)
        p_max = float(ws.cell(r, 14).value or 0.0)
        max_gain_raw = ws.cell(r, 15).value
        max_dd_raw = ws.cell(r, 16).value
        ret_24h_raw = ws.cell(r, 19).value
        ret_48h_raw = ws.cell(r, 20).value
        est_1d = str(ws.cell(r, 21).value or "").strip()
        fib_tag = str(ws.cell(r, 22).value or "").strip()
        rsi_1h = ws.cell(r, 23).value
        res_aud = str(ws.cell(r, 24).value or "").strip()
        paso_pre = str(ws.cell(r, 25).value or "").strip()
        operada = str(ws.cell(r, 26).value or "").strip()

        max_gain_pct = (
            round(float(max_gain_raw) * 100.0, 2)
            if isinstance(max_gain_raw, (int, float))
            else (
                round(((p_max - p_ini) / p_ini) * 100.0, 2)
                if (p_ini > 0 and p_max > 0)
                else 0.0
            )
        )
        max_dd_pct = (
            round(float(max_dd_raw) * 100.0, 2)
            if isinstance(max_dd_raw, (int, float))
            else 0.0
        )

        entry = hist_comp.get(key, {})
        prev_et = int(entry.get("etapa_max", 1))
        entry.update({
            "id": key,
            "symbol": sym,
            "ticker": moneda,
            "fecha_deteccion": fecha,
            "etapa_max": max(prev_et, etapa_max),
            "etiqueta_etapa": (
                entry.get("etiqueta_etapa") if prev_et > etapa_max else etapa_lbl
            ),
            "precio_inicio": (
                p_ini if p_ini > 0 else float(entry.get("precio_inicio") or 0.0)
            ),
            "precio_actual": float(
                entry.get("precio_actual") or p_max or p_ini or 0.0
            ),
            "precio_max": max(
                float(entry.get("precio_max") or 0.0), p_max, p_ini
            ),
            "max_gain_pct": max(
                float(entry.get("max_gain_pct") or 0.0), max_gain_pct
            ),
            "max_dd_pct": min(float(entry.get("max_dd_pct") or 0.0), max_dd_pct),
            "ret_24h_pct": (
                round(float(ret_24h_raw) * 100.0, 2)
                if isinstance(ret_24h_raw, (int, float))
                else entry.get("ret_24h_pct")
            ),
            "ret_48h_pct": (
                round(float(ret_48h_raw) * 100.0, 2)
                if isinstance(ret_48h_raw, (int, float))
                else entry.get("ret_48h_pct")
            ),
            "estructura_1d": est_1d or entry.get("estructura_1d") or "1d",
            "fib_tag": fib_tag or entry.get("fib_tag") or "",
            "rsi_1h": (
                float(rsi_1h)
                if isinstance(rsi_1h, (int, float))
                else entry.get("rsi_1h", 50.0)
            ),
            "resultado_real": (
                res_aud
                or entry.get("resultado_real")
                or "EN_MADURACION (<=3d)"
            ),
            "paso_pre_exp": (
                paso_pre
                or entry.get("paso_pre_exp")
                or ("SÍ (Pre-Exp)" if etapa_max == 3 else "NO")
            ),
            "operada_trader": operada or entry.get("operada_trader") or "NO",
            "origen_dato": (
                origen or entry.get("origen_dato") or "Bot Cazador Táctico"
            ),
        })
        hist_comp[key] = entry
  except Exception as e:
    print(f"⚠️ Error cargando filas históricas desde Excel: {e}")


def actualizar_historial_completo_tactico(
    session, historial, mapa_mkt, mapa_pre=None, grupos=None
):
  mapa_pre = mapa_pre or {}
  grupos = grupos or {}
  hist_comp = historial.setdefault("historial_completo", {})
  _cargar_filas_excel_en_historial(hist_comp)

  hoy_iso = ahora_art().strftime("%Y-%m-%d")
  hoy_dt = ahora_art().date()

  for it_v in grupos.get("VERDE", []):
    sym = it_v["symbol"]
    key = f"{sym}_{hoy_iso}"
    p_ini = float(it_v.get("precio_inicio") or it_v.get("precio_f") or 0.0)
    p_act = float(it_v.get("precio_f") or p_ini)
    if key not in hist_comp and p_ini > 0:
      hist_comp[key] = {
          "id": key,
          "symbol": sym,
          "ticker": it_v.get("base", sym[:-4]),
          "fecha_deteccion": hoy_iso,
          "etapa_max": 1,
          "etiqueta_etapa": (
              "1⭐ VERDE"
              if int(it_v.get("estrellas", 0)) >= 1
              else "VERDE RADAR TOP 5"
          ),
          "precio_inicio": p_ini,
          "precio_actual": p_act,
          "probabilidad": int(it_v.get("probabilidad_pct", 45)),
          "estructura_1d": it_v.get("estructura_1d", "Suelo / Base 1d"),
          "fib_tag": it_v.get("fib_tag", ""),
          "rsi_1h": float(it_v.get("rsi_1h", 50.0)),
          "vol_surge": float(it_v.get("vol_surge", 1.0)),
          "motivo": it_v.get("motivo_ia") or "Top 5 Verde Limpio (Ley 1 & 2)",
          "auditada_completa": False,
      }

  for sym, info in historial.get("graduadas_pre_explosion", {}).items():
    f_iso = info.get("fecha_iso", hoy_iso)
    key = f"{sym}_{f_iso}"
    if key not in hist_comp and float(info.get("precio_ref", 0.0)) > 0:
      hist_comp[key] = {
          "id": key,
          "symbol": sym,
          "ticker": info.get("base", sym[:-4]),
          "fecha_deteccion": f_iso,
          "etapa_max": int(info.get("estrellas", 3)),
          "etiqueta_etapa": "3⭐⭐⭐ ROJO CERTIFICADO",
          "precio_inicio": float(info.get("precio_ref", 0.0)),
          "precio_actual": float(info.get("precio_ref", 0.0)),
          "probabilidad": int(info.get("probabilidad_pct", 70)),
          "estructura_1d": "Recuperación / Base",
          "fib_tag": "Fib Auditado",
          "rsi_1h": 55.0,
          "vol_surge": 1.2,
          "motivo": info.get("origen", "GRADUADA_HISTORICA"),
          "auditada_completa": False,
      }

  if os.path.exists(HISTORIAL_GANADORAS_FILE):
    try:
      with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
        dg = json.load(f)
      for sym, rinfo in (dg.get("registro_verdes") or {}).items():
        if rinfo.get("origen") == "CAZADOR_TACTICO_ROJO":
          f_iso = rinfo.get("fecha_verde", hoy_iso)
          key = f"{sym}_{f_iso}"
          p_ref = float(rinfo.get("precio_verde") or 0.0)
          if key not in hist_comp and p_ref > 0:
            hist_comp[key] = {
                "id": key,
                "symbol": sym,
                "ticker": rinfo.get("ticker", sym[:-4]),
                "fecha_deteccion": f_iso,
                "etapa_max": 3,
                "etiqueta_etapa": "3⭐⭐⭐ ROJO CERTIFICADO",
                "precio_inicio": p_ref,
                "precio_actual": p_ref,
                "probabilidad": 75,
                "estructura_1d": "Suelo / Base 1d",
                "fib_tag": "Fib Auditado",
                "rsi_1h": 55.0,
                "vol_surge": 1.3,
                "motivo": "Importada de Auditoría Excel",
                "auditada_completa": False,
            }
    except Exception:
      pass

  for sym, info in historial.get("posta", {}).items():
    f_iso = info.get("fecha_iso", hoy_iso)
    key = f"{sym}_{f_iso}"
    etapa = int(info.get("etapa", 1))
    etiqueta = (
        "3⭐⭐⭐ ROJO CERTIFICADO"
        if etapa == 3
        else ("2⭐⭐ AMARILLO" if etapa == 2 else "1⭐ VERDE")
    )
    tec = info.get("tec") or {}
    p_ini = float(info.get("precio_inicio", 0.0))
    p_act = float(info.get("precio_actual", p_ini))

    if key not in hist_comp:
      hist_comp[key] = {
          "id": key,
          "symbol": sym,
          "ticker": sym[:-4],
          "fecha_deteccion": f_iso,
          "etapa_max": etapa,
          "etiqueta_etapa": etiqueta,
          "precio_inicio": p_ini,
          "precio_actual": p_act,
          "probabilidad": int(
              info.get("blindaje_etapa1", info.get("prob_actual", 50))
          ),
          "estructura_1d": tec.get("estructura_1d", "1d"),
          "fib_tag": tec.get("fib_tag", ""),
          "rsi_1h": tec.get("rsi_1h", 50.0),
          "vol_surge": tec.get("vol_surge", 1.0),
          "motivo": info.get("motivo", ""),
          "auditada_completa": False,
      }
    else:
      reg = hist_comp[key]
      if etapa >= int(reg.get("etapa_max", 1)):
        reg["etapa_max"] = etapa
        reg["etiqueta_etapa"] = etiqueta
      if p_act > 0:
        reg["precio_actual"] = p_act
      reg["probabilidad"] = max(
          int(reg.get("probabilidad", 50)),
          int(info.get("blindaje_etapa1", info.get("prob_actual", 50))),
      )
      if info.get("motivo"):
        reg["motivo"] = info["motivo"]
      if tec.get("estructura_1d"):
        reg["estructura_1d"] = tec["estructura_1d"]
      if tec.get("fib_tag"):
        reg["fib_tag"] = tec["fib_tag"]

  actualizaciones_klines = 0
  for key, reg in hist_comp.items():
    sym = reg["symbol"]
    tk_up = str(reg.get("ticker") or sym[:-4]).strip().upper()
    reg["en_confluencia"] = bool(
        mapa_pre.get(tk_up, {}).get("en_pre_explosion", False)
    )

    mkt = mapa_mkt.get(sym, {})
    p_act = float(mkt.get("precio_f") or reg.get("precio_actual") or 0.0)
    if p_act > 0:
      reg["precio_actual"] = p_act
    p_ini = float(reg.get("precio_inicio") or 0.0)
    if p_ini <= 0:
      continue

    try:
      d_det = datetime.strptime(reg["fecha_deteccion"], "%Y-%m-%d").date()
      dias_trans = (hoy_dt - d_det).days
    except Exception:
      dias_trans = 0

    if not reg.get("auditada_completa") and actualizaciones_klines < 60:
      ev = _evaluar_evolucion_historica_binance(
          session, sym, reg["fecha_deteccion"], p_ini, p_act
      )
      actualizaciones_klines += 1
      if ev:
        reg.update(ev)
        if dias_trans >= 5:
          reg["auditada_completa"] = True

    var_actual = round(((p_act - p_ini) / p_ini) * 100, 2) if p_act > 0 else 0.0
    reg["var_actual_pct"] = var_actual
    max_g = float(
        reg.get("max_gain_pct")
        if reg.get("max_gain_pct") is not None
        else max(0.0, var_actual)
    )
    max_dd = float(
        reg.get("max_dd_pct")
        if reg.get("max_dd_pct") is not None
        else min(0.0, var_actual)
    )
    reg["max_gain_pct"] = max_g
    reg["max_dd_pct"] = max_dd

    res_prev = str(reg.get("resultado_real") or "").strip()
    if max_g >= 8.0:
      reg["resultado_real"] = "REBOTE_EXITOSO (>=+8%)"
    elif max_g >= 4.0 and res_prev in (
        "",
        "EN_MADURACION (<=3d)",
        "LATERAL_SIN_IMPULSO",
        "INVALIDADA (<-7%)",
    ):
      reg["resultado_real"] = "AVANCE_MODERADO (+4% a +8%)"
    elif not res_prev:
      if dias_trans <= 3:
        reg["resultado_real"] = "EN_MADURACION (<=3d)"
      elif max_dd <= -7.0:
        reg["resultado_real"] = "INVALIDADA (<-7%)"
      else:
        reg["resultado_real"] = "LATERAL_SIN_IMPULSO"

  guardar_historial(historial)
  return hist_comp


# ==============================================================================
# AUDITORÍA DE ESCAPADAS VS GANADORAS DE PRE-EXPLOSIÓN
# ==============================================================================
def auditar_escapadas_ganadoras(hist_comp, mapa_pre=None, mapa_mkt=None):
  mapa_pre = mapa_pre or {}
  mapa_mkt = mapa_mkt or {}
  monedas_capturadas = {
      str(r.get("ticker") or "").strip().upper()
      for r in (hist_comp or {}).values()
      if r.get("ticker")
  }

  ganadoras_unicas = {}
  for tk, info in mapa_pre.items():
    tk_u = str(tk or "").strip().upper()
    if not tk_u or re.match(r"^\d+(\.\d+)?$", tk_u):
      continue
    ganadoras_unicas[tk_u] = info

  total_gan = len(ganadoras_unicas)
  capturadas = sum(1 for tk in ganadoras_unicas if tk in monedas_capturadas)
  tasa_captura = round((capturadas / total_gan) * 100, 1) if total_gan > 0 else 100.0

  escapadas = []
  motivos_cnt = Counter()
  for tk, info in sorted(ganadoras_unicas.items()):
    if tk in monedas_capturadas:
      continue
    sym = f"{tk}USDT"
    mkt = mapa_mkt.get(sym, {})
    p = float(mkt.get("precio_f") or 0.0)
    vol = float(mkt.get("vol_f") or 0.0)
    chg = float(mkt.get("cambio_f") or 0.0)

    if tk in EXCL_RADAR:
      motivo = "EXCLUIDA_EN_RADAR"
    elif p > 0 and (
        not (0.0000001 <= p < 5000.0)
        or not (50_000 <= vol <= 300_000_000)
        or not (-10.0 <= chg <= 25.0)
    ):
      motivo = "FUERA_RANGO_PRECIO_VOL_CHG"
    else:
      motivo = "PENDIENTE_EVALUACION_EN_CICLO"

    motivos_cnt[motivo] += 1
    escapadas.append({
        "ticker": tk,
        "symbol": sym,
        "fecha_ref": info.get("fecha_verde", ""),
        "subida_real_pct": round(float(info.get("subida_real_pct") or 0.0), 2),
        "precio_actual": p,
        "vol_24h_usdt": round(vol, 2),
        "chg_24h_pct": round(chg, 2),
        "motivo_escapada": motivo,
        "accion_sugerida": (
            "Revisar exclusión si es Spot ganadora"
            if motivo == "EXCLUIDA_EN_RADAR"
            else "Activar repesca / revisar umbral de volumen o 24h"
        ),
    })

  return {
      "total_ganadoras_auditadas": total_gan,
      "capturadas_en_cazador": capturadas,
      "escapadas_count": len(escapadas),
      "tasa_captura_pct": tasa_captura,
      "motivos_resumen": dict(motivos_cnt),
      "escapadas": escapadas,
  }


# ==============================================================================
# ASISTENTE IA DEDICADO: CAZADOR TÁCTICO (CALIBRACIÓN DE SETUPS Y STOPS)
# ==============================================================================
def ejecutar_asistente_ia_tactico(
    hist_comp, grupos, mapa_pre=None, mapa_mkt=None
):
  mapa_pre = mapa_pre or {}
  mapa_mkt = mapa_mkt or {}
  registros = list(hist_comp.values())
  total = len(registros)
  hoy_iso = ahora_art().strftime("%Y-%m-%d")

  exitosos = [r for r in registros if r.get("max_gain_pct", 0.0) >= 6.0]
  tasa_exito = round((len(exitosos) / total) * 100, 1) if total > 0 else 0.0
  prom_max_gain = (
      round(sum(r.get("max_gain_pct", 0.0) for r in registros) / total, 2)
      if total > 0
      else 0.0
  )

  dds_ganadoras = [
      abs(r.get("max_dd_pct", 0.0))
      for r in exitosos
      if r.get("max_dd_pct") is not None
  ]
  dd_tipico_rebote = (
      round(sorted(dds_ganadoras)[len(dds_ganadoras) // 2], 2)
      if dds_ganadoras
      else 3.8
  )
  stop_sugerido_global = round(min(7.5, max(3.5, dd_tipico_rebote + 1.2)), 1)

  stats_etapas = []
  for et, nombre_et in [
      (3, "3⭐⭐⭐ ROJO CERTIFICADO"),
      (2, "2⭐⭐ AMARILLO"),
      (1, "1⭐ VERDE"),
  ]:
    sub = [r for r in registros if int(r.get("etapa_max", 1)) == et]
    if sub:
      ok_sub = [r for r in sub if r.get("max_gain_pct", 0.0) >= 6.0]
      dds_sub = [abs(r.get("max_dd_pct", 0.0)) for r in ok_sub] or [
          abs(r.get("max_dd_pct", 0.0)) for r in sub
      ]
      dd_med = (
          round(sorted(dds_sub)[len(dds_sub) // 2], 2) if dds_sub else 3.5
      )
      stats_etapas.append({
          "categoria": nombre_et,
          "cantidad": len(sub),
          "aciertos_6pct": len(ok_sub),
          "efectividad_pct": round((len(ok_sub) / len(sub)) * 100, 1),
          "max_gain_prom_pct": round(
              sum(r.get("max_gain_pct", 0.0) for r in sub) / len(sub), 2
          ),
          "dd_previo_mediano_pct": -dd_med,
          "stop_optimo_pct": -round(min(7.5, max(3.5, dd_med + 1.2)), 1),
      })

  stats_estructuras = []
  for est_1d in ["Suelo / Base 1d", "Recuperación 1d", "Tramo Alto 1d"]:
    sub = [
        r
        for r in registros
        if est_1d.lower() in str(r.get("estructura_1d", "")).lower()
    ]
    if sub:
      ok_sub = [r for r in sub if r.get("max_gain_pct", 0.0) >= 6.0]
      dds_sub = [abs(r.get("max_dd_pct", 0.0)) for r in sub]
      dd_med = (
          round(sorted(dds_sub)[len(dds_sub) // 2], 2) if dds_sub else 3.5
      )
      stats_estructuras.append({
          "categoria": est_1d,
          "cantidad": len(sub),
          "aciertos_6pct": len(ok_sub),
          "efectividad_pct": round((len(ok_sub) / len(sub)) * 100, 1),
          "max_gain_prom_pct": round(
              sum(r.get("max_gain_pct", 0.0) for r in sub) / len(sub), 2
          ),
          "dd_previo_mediano_pct": -dd_med,
          "stop_optimo_pct": -round(min(7.5, max(3.5, dd_med + 1.2)), 1),
      })

  activas_eval = []
  vistas = set()
  for grp_name in ["ROJO", "AMARILLO", "VERDE"]:
    for it in grupos.get(grp_name, []):
      sym = it["symbol"]
      if sym in vistas:
        continue
      vistas.add(sym)
      est = int(it.get("estrellas", 0))
      st_rep = obtener_stats_recurrencia_coin(
          hist_comp,
          it["base"],
          hoy_iso,
          mapa_pre,
          escalada_activa=(grp_name in ("ROJO", "AMARILLO")),
          es_verde_limpio=True,
      )
      rep_ef = st_rep["rep_efectiva"]
      en_conf = st_rep["en_confluencia"]
      prob_seg = st_rep["prob_historica_segmento"]
      accion_prio = st_rep["accion_prioridad"]
      fib_exacto = it.get("fib_tag", "")
      stop_coin = (
          -stop_sugerido_global
          if est >= 2
          else -round(stop_sugerido_global + 0.8, 1)
      )
      accion = it.get("modo_leyes") or (
          (
              "APROBADA_A_PRE_EXPLOSION"
              if (rep_ef >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] or en_conf)
              else "RETENER_EN_CAZADOR (REP<3)"
          )
          if grp_name == "ROJO"
          else (
              "EN_OBSERVACION_PRE_ROJO"
              if grp_name == "AMARILLO"
              else "RADAR_VERDE_LIMPIO_LEY1"
          )
      )
      activas_eval.append({
          "symbol": sym,
          "ticker": it["base"],
          "etapa_actual": grp_name,
          "estrellas": est,
          "blindaje_pct": it.get("probabilidad_pct", 50),
          "conv_historica_segmento_pct": prob_seg,
          "accion_prioridad": accion_prio,
          "score_ley6": it.get("score_ley6", 50.0),
          "recurrencia": rep_ef,
          "en_confluencia": en_conf,
          "precio_inicio": it.get("precio_inicio", it.get("precio_f", 0.0)),
          "precio_actual": it.get("precio_f", 0.0),
          "var_seq_pct": it.get("var_seq", 0.0),
          "estructura_1d": it.get("estructura_1d", ""),
          "fib_tag": fib_exacto,
          "rsi_1h": it.get("rsi_1h", 50.0),
          "vol_surge": it.get("vol_surge", 1.0),
          "stop_sugerido_pct": stop_coin,
          "horizonte_horas": 48 if grp_name == "ROJO" else 72,
          "accion_matriz": f"{accion_prio} | {accion}",
          "dictamen_ia": it.get("motivo_ia")
          or (
              f"[{accion_prio}] Setup {grp_name} limpio (Rep {rep_ef} |"
              f" Conv.Hist {prob_seg}%"
              f"{' | Confluencia' if en_conf else ''} | Score"
              f" {it.get('score_ley6', 50)}) en {it.get('estructura_1d', '1d')}"
              f" ({fib_exacto})."
          ),
      })

  aud_escapadas = auditar_escapadas_ganadoras(hist_comp, mapa_pre, mapa_mkt)

  diagnostico_global = (
      f"Base histórica de {total} señales tácticas auditadas con captura"
      f" {aud_escapadas['tasa_captura_pct']}% sobre ganadoras"
      f" ({aud_escapadas['escapadas_count']} escapadas detectadas). Stop"
      f" óptimo calibrado en -{stop_sugerido_global}%."
  )

  if GEMINI_API_KEY and genai is not None and (activas_eval or stats_etapas):
    try:
      client = genai.Client(api_key=GEMINI_API_KEY)
      resumen_stats = "\n".join([
          f"- {s['categoria']}: {s['cantidad']} señales, efectividad"
          f" {s['efectividad_pct']}%, máx gain prom +{s['max_gain_prom_pct']}%,"
          f" DD previo {s['dd_previo_mediano_pct']}%"
          for s in (stats_etapas + stats_estructuras)
      ])
      resumen_act = "\n".join([
          f"- {a['ticker']} ({a['etapa_actual']}, [{a['accion_prioridad']}],"
          f" blindaje {a['blindaje_pct']}%, convHist"
          f" {a['conv_historica_segmento_pct']}%, Rep {a['recurrencia']},"
          f" Conf={'SI' if a['en_confluencia'] else 'NO'}): var"
          f" {a['var_seq_pct']:+.1f}%, {a['estructura_1d']}, {a['fib_tag']},"
          f" RSI {a['rsi_1h']}"
          for a in activas_eval[:10]
      ])
      prompt = (
          "Sos el Asistente IA de Etapa 1 (CAZADOR TÁCTICO) en Binance Spot"
          " bajo las 6 Leyes de Trading (Benchmarks reales:"
          " Rep>=3+Escalada="
          f"{BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}%, Escalada="
          f"{BENCHMARK_CONVERSION['ESCALADA_COLOR_SI']}%, Confluencia="
          f"{BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%, 1 Aparición="
          f"{BENCHMARK_CONVERSION['APARICION_SOLA_1']}%). Analizá el historial"
          " real y las señales activas, y devolvé SOLO JSON válido:\n"
          '{"diagnostico_global":"2 oraciones concretas sobre qué setups'
          " funcionan mejor y qué stop usar para evitar barridas\","
          ' "dictamenes":{"TICKER":"recomendación táctica de 1 línea con'
          ' gestión de riesgo"}}\n\nEstadísticas'
          f" reales:\n{resumen_stats}\n\nSeñales activas:\n{resumen_act}"
      )
      for mod in MODELOS_GEMINI_TACTICO:
        try:
          resp = client.models.generate_content(model=mod, contents=prompt)
          if resp and resp.text:
            raw = resp.text.strip()
            raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw).strip()
            parsed = json.loads(raw)
            if isinstance(parsed, dict):
              if parsed.get("diagnostico_global"):
                diagnostico_global = str(parsed["diagnostico_global"]).strip()
              d_map = parsed.get("dictamenes") or {}
              for a in activas_eval:
                if a["ticker"] in d_map:
                  txt_d = str(d_map[a["ticker"]]).strip()
                  txt_d = re.sub(
                      r"\bRep\s+\d+\b", f"Rep {a['recurrencia']}", txt_d
                  )
                  if a["fib_tag"]:
                    txt_d = re.sub(
                        r"(?:Zona Dorada\s+)?Fib\s*\([^)]+\)",
                        a["fib_tag"],
                        txt_d,
                    )
                  a["dictamen_ia"] = txt_d
              break
        except Exception:
          continue
    except Exception as e:
      print(f"⚠️ Fallback Asistente IA Táctico: {e}")

  reporte_json = {
      "etapa": "CAZADOR_TACTICO",
      "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
      "total_senales_historicas": total,
      "tasa_exito_6pct": tasa_exito,
      "prom_max_gain_pct": prom_max_gain,
      "dd_tipico_previo_rebote_pct": -dd_tipico_rebote,
      "stop_optimo_sugerido_pct": -stop_sugerido_global,
      "benchmark_conversion_filtros": BENCHMARK_CONVERSION,
      "diagnostico_global": diagnostico_global,
      "auditoria_escapadas": aud_escapadas,
      "auditoria_por_etapa": stats_etapas,
      "auditoria_por_estructura": stats_estructuras,
      "senales_activas_evaluadas": activas_eval,
  }

  try:
    with open(REPORTE_IA_TACTICO_FILE, "w", encoding="utf-8") as f:
      json.dump(reporte_json, f, ensure_ascii=False, indent=2)
  except Exception as e:
    print(f"⚠️ Error guardando {REPORTE_IA_TACTICO_FILE}: {e}")

  return reporte_json


# ==============================================================================
# CONSTRUCCIÓN / ACTUALIZACIÓN BLINDADA DEL EXCEL MAESTRO
# ==============================================================================
def _map_etapa_a_cat(etiqueta_etapa: str) -> str:
  up = str(etiqueta_etapa or "").upper()
  if "ROJ" in up or "3⭐⭐⭐" in up:
    return "ROJA"
  if "AMAR" in up or "2⭐⭐" in up:
    return "AMARILLA"
  return "VERDE"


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
  SUBHDR_FILL = PatternFill("solid", fgColor="334155")
  FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
  FONT_SUB = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
  FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
  THIN = Side(style="thin", color="CBD5E1")
  BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

  for ws, tit in [
      (ws1, "CAZADOR TÁCTICO • RESUMEN MENSUAL IA"),
      (ws2, "CAZADOR TÁCTICO • RADAR ACTIVO IA EN TIEMPO REAL"),
      (ws3, "CAZADOR TÁCTICO • REGISTRO MAESTRO CONSOLIDADO"),
      (ws4, "CAZADOR TÁCTICO • RANKING MAESTRO DE MONEDAS ÚNICAS"),
      (ws5, "CAZADOR TÁCTICO • AUDITORÍA DE SETUPS Y CALIBRACIÓN"),
      (ws7, "CAZADOR TÁCTICO • AUDITORÍA DE ESCAPADAS VS GANADORAS"),
  ]:
    ws.merge_cells("A1:K1")
    ws.merge_cells("A2:K2")
    ws["A1"] = tit
    ws["A1"].font = FONT_TITLE
    ws["A2"].font = FONT_SUB
    for rb in (1, 2):
      for cb in range(1, 12):
        ws.cell(rb, cb).fill = HDR_FILL if rb == 1 else SUBHDR_FILL

  ws1["A4"] = "PERÍODO (AAAA-MM)"
  ws1["B4"] = ahora_art().strftime("%Y-%m")
  hdrs1 = ["MÉTRICA", "VALOR", "DETALLE"]
  for ci, ht in enumerate(hdrs1, 1):
    c = ws1.cell(6, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER
  kpis1 = [
      (
          "Señales Totales del Mes",
          "=COUNTIF('3_REGISTRO_MAESTRO'!$C$5:$C$5000,B4)",
          "Cantidad de detecciones en el período",
      ),
      (
          "Aprobadas a Pre-Explosión (Ley 1)",
          "=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C$5000,B4,'3_REGISTRO_MAESTRO'!$AH$5:$AH$5000,\"APROBADA_A_PRE_EXPLOSION\")",
          "Cumplen potencial limpio + Rep>=3 + Escalada (69.8%)",
      ),
      (
          "Confluencia Cazador + Pre-Exp",
          "=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C$5000,B4,'3_REGISTRO_MAESTRO'!$AI$5:$AI$5000,\"SÍ*\")",
          "Detectadas en ambos radares (65.5% conv.)",
      ),
      (
          "Rebotes Exitosos (>= +8%)",
          "=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C$5000,B4,'3_REGISTRO_MAESTRO'!$O$5:$O$5000,\">=0.08\")",
          "Señales que alcanzaron +8% o más",
      ),
      (
          "Descartadas Maleza / Caída Libre",
          "=COUNTIFS('3_REGISTRO_MAESTRO'!$C$5:$C$5000,B4,'3_REGISTRO_MAESTRO'!$AH$5:$AH$5000,\"DESCARTADA_MALEZA\")",
          "Bloqueadas por Filtro Ley 1",
      ),
  ]
  for idx, (m, f_val, det) in enumerate(kpis1, 7):
    ws1.cell(idx, 1, m).border = BORDER
    c_v = ws1.cell(idx, 2, f_val)
    c_v.border = BORDER
    c_v.number_format = "#,##0"
    ws1.cell(idx, 3, det).border = BORDER

  hdrs2 = [
      "MONEDA",
      "ETAPA ACTUAL",
      "BLINDAJE IA",
      "PRECIO INICIO",
      "PRECIO ACTUAL",
      "VAR %",
      "ESTRUCTURA 1D",
      "FIBONACCI 4H",
      "STOP ÓPTIMO",
      "ACCIÓN / PRIORIDAD",
      "DICTAMEN IA",
  ]
  for ci, ht in enumerate(hdrs2, 1):
    c = ws2.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER

  hdrs3 = [
      "ID",
      "Fecha",
      "Período (AAAA-MM)",
      "Nombre Mes",
      "Hora",
      "Moneda",
      "Catalogación",
      "Etapa / Blindaje",
      "Precio Inicial ($)",
      "Var. 24h Detec. (%)",
      "Vol. 1h (x)",
      "Taker Buy (%)",
      "Contexto BTC",
      "Precio Máximo ($)",
      "Máx. Subida (%)",
      "Máx. Caída DD (%)",
      "Tiempo al Pico (h)",
      "Orden Movimiento",
      "Retorno 24h (%)",
      "Retorno 48h (%)",
      "Estructura 1D",
      "Fibonacci",
      "RSI 1h",
      "Resultado Auditado",
      "Pasó Pre-Exp",
      "Operada Trader",
      "Origen Dato",
  ]
  for ci, ht in enumerate(hdrs3, 1):
    c = ws3.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER

  hdrs4 = [
      "N°",
      "Moneda",
      "Rep. Históricas",
      "Rep. Mes Actual",
      "Veces VERDE",
      "Veces AMARILLA",
      "Veces ROJA",
      "% Verdes",
      "1ª Aparición",
      "Última Aparición",
      "Mejor Subida (%)",
      "Peor Caída DD (%)",
      "Tiempo Prom. Pico (h)",
      "Veces Subió 1°",
      "Rebotes >= +8%",
      "Catalogación Dominante",
      "Diagnóstico / Prioridad",
  ]
  for ci, ht in enumerate(hdrs4, 1):
    c = ws4.cell(4, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER

  hdrs5 = [
      "CATEGORÍA / SETUP",
      "SEÑALES",
      "ACIERTOS >=6%",
      "EFECTIVIDAD %",
      "MÁX GAIN PROM",
      "DD MEDIANO",
      "STOP ÓPTIMO",
  ]
  for ci, ht in enumerate(hdrs5, 1):
    c = ws5.cell(5, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER

  return wb


def _aplicar_formulas_leyes_excel(wb):
  ws_res = wb["1_RESUMEN_MENSUAL_IA"]
  ws_reg = wb["3_REGISTRO_MAESTRO"]
  ws_mon = wb["4_RANKING_MONEDAS"]
  ws_aud = wb["5_AUDITORIA_SETUPS"]
  max_r_dyn = max(5000, ws_reg.max_row + 500)
  mes_actual_str = ahora_art().strftime("%Y-%m")

  for ws_tmp in (ws_res, ws_aud):
    for r in range(1, ws_tmp.max_row + 1):
      for c in range(1, ws_tmp.max_column + 1):
        val = ws_tmp.cell(r, c).value
        if (
            isinstance(val, str)
            and val.startswith("=")
            and "3_REGISTRO_MAESTRO" in val
        ):
          val_upd = re.sub(
              r"(\$?[A-Z]+\$)(\d+)",
              lambda m: f"{m.group(1)}{max_r_dyn}"
              if int(m.group(2)) > 100
              else m.group(0),
              val,
          )
          ws_tmp.cell(r, c).value = val_upd

  HDR_FILL = PatternFill("solid", fgColor="1E293B")
  SUBHDR_FILL = PatternFill("solid", fgColor="334155")
  GREEN_SOFT = PatternFill("solid", fgColor="DCFCE7")
  AMBER_SOFT = PatternFill("solid", fgColor="FEF3C7")
  RED_SOFT = PatternFill("solid", fgColor="FEE2E2")
  BLUE_SOFT = PatternFill("solid", fgColor="DBEAFE")
  ACCENT_FILL = PatternFill("solid", fgColor="E2E8F0")

  FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
  FONT_SUB = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
  FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
  FONT_BODY = Font(name="Calibri", size=10, color="0F172A")
  FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="0F172A")
  THIN = Side(style="thin", color="CBD5E1")
  BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

  headers_ab_aj = [
      (28, "Filtro Caída Libre"),
      (29, "Filtro Falso Verde"),
      (30, "Recurrencia Moneda"),
      (31, "Recurrencia >= 3 (Ley 1)"),
      (32, "Escalada Color (🟢->🟡->🔴)"),
      (33, "Clasificación Potencial Verde"),
      (34, "Entrega a Pre-Explosión (Ley 1)"),
      (35, "Confluencia Cazador + Pre-Exp"),
      (36, "Motivo / Diagnóstico 6 Leyes"),
  ]
  for col_idx, h_txt in headers_ab_aj:
    c = ws_reg.cell(4, col_idx, h_txt)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )
    c.border = BORDER

  for r in range(5, ws_reg.max_row + 1):
    if not ws_reg.cell(r, 6).value:
      continue
    if not ws_reg.cell(r, 15).value:
      ws_reg.cell(
          r,
          15,
          f'=IF(AND(ISNUMBER(I{r}),ISNUMBER(N{r}),I{r}>0),(N{r}-I{r})/I{r},0)',
      )
    ws_reg.cell(
        r,
        28,
        f'=IF(G{r}="","",IF(OR(ISNUMBER(SEARCH("INVALIDADA",X{r})),AND(ISNUMBER(P{r}),P{r}<=-0.095),AND(ISNUMBER(J{r}),J{r}<=-0.065,R{r}="CAYÓ PRIMERO")),"CAIDA_LIBRE","OK"))',
    )
    ws_reg.cell(
        r,
        29,
        f'=IF(G{r}="","",IF(AB{r}="CAIDA_LIBRE","FALSO_VERDE_CAIDA",IF(AND(G{r}="VERDE",R{r}="CAYÓ PRIMERO",ISNUMBER(P{r}),P{r}<=-0.045),"FALSO_VERDE_CAE_1RO",IF(AND(G{r}="VERDE",R{r}="LATERAL",AND(ISNUMBER(O{r}),O{r}<0.035)),"FALSO_VERDE_LATERAL","NO_FALSO_VERDE"))))',
    )
    ws_reg.cell(r, 30, f'=IF(F{r}="","",COUNTIF($F$5:$F${max_r_dyn},F{r}))')
    ws_reg.cell(r, 31, f'=IF(F{r}="","",IF(AD{r}>=3,"SI (>=3)","NO (<3)"))')
    ws_reg.cell(
        r,
        32,
        f'=IF(F{r}="","",IF(COUNTIFS($F$5:$F${max_r_dyn},F{r},$G$5:$G${max_r_dyn},"ROJA")>=1,"SI (🟢->🟡->🔴)",IF(COUNTIFS($F$5:$F${max_r_dyn},F{r},$G$5:$G${max_r_dyn},"AMARILLA")>=1,"PARCIAL (🟢->🟡)","NO (SOLO VERDE)")))',
    )
    ws_reg.cell(
        r,
        33,
        f'=IF(G{r}="","",IF(G{r}<>"VERDE","OTRA_ETAPA ("&G{r}&")",IF(OR(AB{r}="CAIDA_LIBRE",AC{r}<>"NO_FALSO_VERDE"),"FALSO_VERDE / DESCARTAR",IF(R{r}="SUBIÓ PRIMERO","POTENCIAL_SUBIDA (ALTA)","POTENCIAL_SUBIDA (MEDIO)"))))',
    )
    ws_reg.cell(
        r,
        34,
        f'=IF(G{r}="","",IF(G{r}<>"VERDE","NO_APLICA_ETAPA",IF(LEFT(AG{r},11)="FALSO_VERDE","DESCARTADA_MALEZA",IF(AND(AD{r}>=3,LEFT(AF{r},2)="SI"),"APROBADA_A_PRE_EXPLOSION","RETENER_EN_CAZADOR"))))',
    )
    ws_reg.cell(
        r,
        36,
        (
            f'=IF(G{r}="","",'
            f'IF(G{r}<>"VERDE","Etapa "&G{r}&" en embudo interno Cazador",'
            f'IF(AH{r}="DESCARTADA_MALEZA","Bloqueada: "&AC{r},'
            f'IF(AH{r}="RETENER_EN_CAZADOR","Potencial limpio pero falta Recurrencia >=3 o confirmación ROJA",'
            f'"Cumple Ley 1 completa (Potencial + Rep>=3 + Escalada ROJA 69.8% conv.) -> Pasar a Pre-Explosión"))))'
        ),
    )
    for c_i in range(28, 37):
      cell = ws_reg.cell(r, c_i)
      cell.font = FONT_BOLD if c_i in (33, 34, 35) else FONT_BODY
      cell.border = BORDER
      cell.alignment = Alignment(
          horizontal="center" if c_i < 36 else "left", vertical="center"
      )

  headers_r_v = [
      (18, "Recurrencia >= 3 (Ley 1)"),
      (19, "Escalada Color (🟢->🟡->🔴)"),
      (20, "Señales Verde Limpias"),
      (21, "Confluencia Pre-Exp"),
      (22, "Pase a Pre-Explosión Verde"),
  ]
  for col_idx, h_txt in headers_r_v:
    c = ws_mon.cell(4, col_idx, h_txt)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.alignment = Alignment(
        horizontal="center", vertical="center", wrap_text=True
    )
    c.border = BORDER

  for r in range(5, 505):
    ws_mon.cell(r, 1, f'=IF(B{r}="","",ROW()-4)')
    ws_mon.cell(
        r,
        3,
        f'=IF(B{r}="","",COUNTIF(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}))',
    )
    c_rep_mes = ws_mon.cell(
        r,
        4,
        f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$C$5:$C${max_r_dyn},"{mes_actual_str}"))',
    )
    c_rep_mes.number_format = "#,##0"
    ws_mon.cell(
        r,
        5,
        f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"VERDE"))',
    )
    ws_mon.cell(
        r,
        6,
        f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"AMARILLA"))',
    )
    ws_mon.cell(
        r,
        7,
        f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$G$5:$G${max_r_dyn},"ROJA"))',
    )
    c_pct_v = ws_mon.cell(r, 8, f'=IF(OR(B{r}="",C{r}=0),"",E{r}/C{r})')
    c_pct_v.number_format = "0.0%"
    c_f_ini = ws_mon.cell(
        r,
        9,
        f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(MINIFS(\'3_REGISTRO_MAESTRO\'!$B$5:$B${max_r_dyn},\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}),""))',
    )
    c_f_ini.number_format = "dd/mm/yyyy"
    c_f_ult = ws_mon.cell(
        r,
        10,
        f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(MAXIFS(\'3_REGISTRO_MAESTRO\'!$B$5:$B${max_r_dyn},\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}),""))',
    )
    c_f_ult.number_format = "dd/mm/yyyy"
    c_max_sub = ws_mon.cell(
        r,
        11,
        f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(MAXIFS(\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}),0))',
    )
    c_max_sub.number_format = "+0.00%;-0.00%;0.00%"
    c_min_dd = ws_mon.cell(
        r,
        12,
        f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(MINIFS(\'3_REGISTRO_MAESTRO\'!$P$5:$P${max_r_dyn},\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}),0))',
    )
    c_min_dd.number_format = "+0.00%;-0.00%;0.00%"
    ws_mon.cell(
        r,
        13,
        f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(AVERAGEIFS(\'3_REGISTRO_MAESTRO\'!$Q$5:$Q${max_r_dyn},\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r}),0))',
    )
    ws_mon.cell(
        r,
        14,
        f'=IF(OR(B{r}="",C{r}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$R$5:$R${max_r_dyn},"SUBIÓ PRIMERO"))',
    )
    ws_mon.cell(
        r,
        15,
        f'=IF(OR(B{r}="",C{r}=0),"",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$O$5:$O${max_r_dyn},">=0.08"))',
    )
    ws_mon.cell(r, 18, f'=IF(B{r}="","",IF(C{r}>=3,"SI","NO"))')
    ws_mon.cell(
        r,
        19,
        f'=IF(B{r}="","",IF(AND(E{r}>=1,G{r}>=1),"SI (ROJA)",IF(AND(E{r}>=1,F{r}>=1),"PARCIAL (AMAR)","NO")))',
    )
    ws_mon.cell(
        r,
        20,
        f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$AG$5:$AG${max_r_dyn},"POTENCIAL_SUBIDA*"))',
    )
    ws_mon.cell(
        r,
        21,
        f'=IF(B{r}="","",IF(COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${max_r_dyn},B{r},\'3_REGISTRO_MAESTRO\'!$AI$5:$AI${max_r_dyn},"SÍ*")>=1,"SÍ (65.5%)","NO"))',
    )
    ws_mon.cell(
        r,
        22,
        f'=IF(B{r}="","",IF(AND(R{r}="SI",LEFT(S{r},2)="SI",T{r}>=1),"APROBADA_A_PRE_EXPLOSION",IF(AND(E{r}>=1,T{r}=0),"DESCARTADA_MALEZA","RETENER_EN_CAZADOR")))',
    )
    for c_i in range(18, 23):
      cell = ws_mon.cell(r, c_i)
      cell.font = FONT_BOLD if c_i in (21, 22) else FONT_BODY
      cell.border = BORDER
      cell.alignment = Alignment(horizontal="center", vertical="center")

  if "6_FILTRO_POTENCIAL_VERDE" not in wb.sheetnames:
    ws6 = wb.create_sheet("6_FILTRO_POTENCIAL_VERDE")
  else:
    ws6 = wb["6_FILTRO_POTENCIAL_VERDE"]

  ws6.merge_cells("A1:F1")
  ws6.merge_cells("A2:F2")
  ws6["A1"] = (
      "CAZADOR TÁCTICO • EMBUDO 6 LEYES (RECURRENCIA >=3 + ESCALADA +"
      " CONFLUENCIA)"
  )
  ws6["A2"] = (
      "Conteo dinámico vinculado a 3_REGISTRO_MAESTRO (Benchmarks:"
      " Rep>=3+Escalada"
      f" {BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}% | Escalada SÍ"
      f" {BENCHMARK_CONVERSION['ESCALADA_COLOR_SI']}% | Confluencia"
      f" {BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)"
  )
  for r_b in (1, 2):
    for c_b in range(1, 7):
      ws6.cell(r_b, c_b).fill = HDR_FILL if r_b == 1 else SUBHDR_FILL
  ws6["A1"].font = FONT_TITLE
  ws6["A2"].font = FONT_SUB

  hdrs6 = [
      "SEGMENTO / FILTRO DE DATOS",
      "SEÑALES",
      "% DEL TOTAL",
      "REBOTE >= +8% (REAL)",
      "BENCHMARK AUDITORÍA",
      "DESTINO OPERATIVO",
  ]
  for c_i, h_t in enumerate(hdrs6, 1):
    c = ws6.cell(4, c_i, h_t)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER

  filas6 = [
      [
          "1. VERDE TOTAL (Universo Bruto)",
          f"=COUNTIF('3_REGISTRO_MAESTRO'!$G$5:$G${max_r_dyn},\"VERDE\")",
          "=IF(B5=0,0,B5/B5)",
          f"=IF(B5=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_r_dyn},\"VERDE\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_r_dyn},\">=0.08\")/B5)",
          BENCHMARK_CONVERSION["VERDE_INICIAL_TODAS"] / 100.0,
          "Universo bruto detectado en Verde",
          ACCENT_FILL,
      ],
      [
          "2. RECURRENCIA >= 3 + ESCALADA ROJA",
          f"=COUNTIF('3_REGISTRO_MAESTRO'!$AH$5:$AH${max_r_dyn},\"APROBADA_A_PRE_EXPLOSION\")",
          "=IF(B5=0,0,B6/B5)",
          f"=IF(B6=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$AH$5:$AH${max_r_dyn},\"APROBADA_A_PRE_EXPLOSION\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_r_dyn},\">=0.08\")/B6)",
          BENCHMARK_CONVERSION["RECURRENCIA_3_MAS_ESCALADA"] / 100.0,
          "Filtro Elite: Pasa a Pre-Explosión Verde",
          GREEN_SOFT,
      ],
      [
          "3. ESCALADA DE COLOR (🟢->🟡/🔴)",
          f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_r_dyn},\"VERDE\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_r_dyn},\"SI*\")",
          "=IF(B5=0,0,B7/B5)",
          f"=IF(B7=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_r_dyn},\"VERDE\",'3_REGISTRO_MAESTRO'!$AF$5:$AF${max_r_dyn},\"SI*\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_r_dyn},\">=0.08\")/B7)",
          BENCHMARK_CONVERSION["ESCALADA_COLOR_SI"] / 100.0,
          "Confirmación de momentum secuencial",
          GREEN_SOFT,
      ],
      [
          "4. CONFLUENCIA CAZADOR + PRE-EXP",
          f"=COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_r_dyn},\"VERDE\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_r_dyn},\"SÍ*\")",
          "=IF(B5=0,0,B8/B5)",
          f"=IF(B8=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_r_dyn},\"VERDE\",'3_REGISTRO_MAESTRO'!$AI$5:$AI${max_r_dyn},\"SÍ*\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_r_dyn},\">=0.08\")/B8)",
          BENCHMARK_CONVERSION["CONFLUENCIA_CAZADOR_PRE"] / 100.0,
          "Detectada en ambos radares simultáneamente",
          BLUE_SOFT,
      ],
      [
          "5. RETENER_EN_CAZADOR (Sin Escalada / Rep<3)",
          f"=COUNTIF('3_REGISTRO_MAESTRO'!$AH$5:$AH${max_r_dyn},\"RETENER_EN_CAZADOR\")",
          "=IF(B5=0,0,B9/B5)",
          f"=IF(B9=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$AH$5:$AH${max_r_dyn},\"RETENER_EN_CAZADOR\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_r_dyn},\">=0.08\")/B9)",
          BENCHMARK_CONVERSION["SIN_ESCALADA_NO"] / 100.0,
          "Esperar Rep>=3 o escalada de color",
          AMBER_SOFT,
      ],
      [
          "6. DESCARTADA_MALEZA (Caída / 1 Aparición)",
          f"=COUNTIF('3_REGISTRO_MAESTRO'!$AH$5:$AH${max_r_dyn},\"DESCARTADA_MALEZA\")",
          "=IF(B5=0,0,B10/B5)",
          f"=IF(B10=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$AH$5:$AH${max_r_dyn},\"DESCARTADA_MALEZA\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_r_dyn},\">=0.08\")/B10)",
          BENCHMARK_CONVERSION["APARICION_SOLA_1"] / 100.0,
          "Bloqueada de raíz por Ley 1",
          RED_SOFT,
      ],
  ]
  for idx, (lbl, f_cnt, f_pct, f_win, bench_val, dest, fl) in enumerate(filas6):
    rn = 5 + idx
    for c_i, val in enumerate(
        [lbl, f_cnt, f_pct, f_win, bench_val, dest], 1
    ):
      cell = ws6.cell(rn, c_i, val)
      cell.font = FONT_BOLD if c_i in (1, 4, 5) else FONT_BODY
      cell.fill = fl
      cell.border = BORDER
      if c_i == 2:
        cell.number_format = "#,##0"
      elif c_i in (3, 4, 5):
        cell.number_format = "0.0%"

  ws6.cell(
      11, 1, "TOTAL CONTROL EMBUDO EXCLUYENTE (Aprobada + Retener + Descartada)"
  ).font = FONT_BOLD
  ws6.cell(11, 2, "=B6+B9+B10").number_format = "#,##0"
  ws6.cell(11, 3, "=IF(B5=0,0,B11/B5)").number_format = "0.0%"
  ws6.cell(
      11,
      4,
      f"=IF(B11=0,0,COUNTIFS('3_REGISTRO_MAESTRO'!$G$5:$G${max_r_dyn},\"VERDE\",'3_REGISTRO_MAESTRO'!$AH$5:$AH${max_r_dyn},\"<>\",'3_REGISTRO_MAESTRO'!$O$5:$O${max_r_dyn},\">=0.08\")/B11)",
  ).number_format = "0.0%"
  ws6.cell(11, 5, "=B11/B5").number_format = "0.0%"
  ws6.cell(11, 6, "Suma excluyente 100% sobre Verde")


def _poblar_hoja_escapadas(wb, reporte_ia):
  if "7_AUDITORIA_ESCAPADAS" not in wb.sheetnames:
    ws7 = wb.create_sheet("7_AUDITORIA_ESCAPADAS")
  else:
    ws7 = wb["7_AUDITORIA_ESCAPADAS"]

  HDR_FILL = PatternFill("solid", fgColor="1E293B")
  SUBHDR_FILL = PatternFill("solid", fgColor="334155")
  GREEN_SOFT = PatternFill("solid", fgColor="DCFCE7")
  RED_SOFT = PatternFill("solid", fgColor="FEE2E2")
  AMBER_SOFT = PatternFill("solid", fgColor="FEF3C7")
  FONT_TITLE = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
  FONT_SUB = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
  FONT_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
  FONT_BODY = Font(name="Calibri", size=10, color="0F172A")
  FONT_BOLD = Font(name="Calibri", size=10, bold=True, color="0F172A")
  THIN = Side(style="thin", color="CBD5E1")
  BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

  ws7.delete_rows(1, ws7.max_row + 10)
  ws7.merge_cells("A1:H1")
  ws7.merge_cells("A2:H2")
  ws7["A1"] = "CAZADOR TÁCTICO • AUDITORÍA DE ESCAPADAS VS GANADORAS"
  ws7["A2"] = (
      "Control diario de cobertura (meta 98%) y diagnóstico de ganadoras no"
      " capturadas previamente"
  )
  for rb in (1, 2):
    for cb in range(1, 9):
      ws7.cell(rb, cb).fill = HDR_FILL if rb == 1 else SUBHDR_FILL
  ws7["A1"].font = FONT_TITLE
  ws7["A2"].font = FONT_SUB

  aud = reporte_ia.get("auditoria_escapadas") or {}
  resumen_kpis = [
      ("Ganadoras Auditadas", aud.get("total_ganadoras_auditadas", 0), "#,##0"),
      ("Capturadas en Cazador", aud.get("capturadas_en_cazador", 0), "#,##0"),
      ("Escapadas Detectadas", aud.get("escapadas_count", 0), "#,##0"),
      (
          "Tasa de Captura Real",
          round(float(aud.get("tasa_captura_pct", 0.0)) / 100.0, 4),
          "0.0%",
      ),
  ]
  for idx, (lbl, val, num_fmt) in enumerate(resumen_kpis):
    col_start = idx * 2 + 1
    c_l = ws7.cell(4, col_start, lbl)
    c_l.font = FONT_BOLD
    c_l.fill = SUBHDR_FILL
    c_l.font = FONT_HDR
    c_l.border = BORDER
    c_v = ws7.cell(4, col_start + 1, val)
    c_v.font = FONT_BOLD
    c_v.fill = GREEN_SOFT if idx in (1, 3) else AMBER_SOFT
    c_v.number_format = num_fmt
    c_v.border = BORDER

  hdrs7 = [
      "N°",
      "MONEDA",
      "FECHA REF.",
      "SUBIDA REAL (%)",
      "PRECIO ACTUAL",
      "VOLUMEN 24H",
      "MOTIVO ESCAPADA",
      "ACCIÓN SUGERIDA",
  ]
  for ci, ht in enumerate(hdrs7, 1):
    c = ws7.cell(6, ci, ht)
    c.font = FONT_HDR
    c.fill = HDR_FILL
    c.border = BORDER
    c.alignment = Alignment(horizontal="center", vertical="center")

  escapadas = aud.get("escapadas") or []
  for idx, esc in enumerate(escapadas, start=7):
    ws7.cell(idx, 1, idx - 6).border = BORDER
    c_tk = ws7.cell(idx, 2, esc.get("ticker", ""))
    c_tk.font = FONT_BOLD
    c_tk.fill = RED_SOFT
    c_tk.border = BORDER
    ws7.cell(idx, 3, esc.get("fecha_ref", "")).border = BORDER
    c_sub = ws7.cell(
        idx, 4, round(float(esc.get("subida_real_pct") or 0.0) / 100.0, 4)
    )
    c_sub.number_format = "+0.00%;-0.00%;0.00%"
    c_sub.border = BORDER
    c_p = ws7.cell(idx, 5, float(esc.get("precio_actual") or 0.0))
    c_p.number_format = "$#,##0.00000"
    c_p.border = BORDER
    c_v = ws7.cell(idx, 6, float(esc.get("vol_24h_usdt") or 0.0))
    c_v.number_format = "$#,##0"
    c_v.border = BORDER
    c_m = ws7.cell(idx, 7, esc.get("motivo_escapada", ""))
    c_m.font = FONT_BODY
    c_m.border = BORDER
    c_a = ws7.cell(idx, 8, esc.get("accion_sugerida", ""))
    c_a.font = FONT_BODY
    c_a.border = BORDER


def _autoajustar_columnas_excel(wb):
  for ws in wb.worksheets:
    for col in ws.columns:
      col_idx = col[0].column
      col_letter = get_column_letter(col_idx)
      max_len = 12
      for cell in col[:80]:
        val = str(cell.value or "")
        if not val.startswith("="):
          max_len = max(max_len, min(48, len(val) + 3))
      ws.column_dimensions[col_letter].width = max_len


def generar_excel_tactico(hist_comp, reporte_ia):
  base_source = None
  for candidate in [EXCEL_TACTICO_FILE, MAESTRO_BASE_FILE, PRECISION_V3_FILE]:
    if candidate and os.path.exists(candidate):
      base_source = candidate
      break

  if base_source:
    wb = openpyxl.load_workbook(base_source)
    required_sheets = {
        "1_RESUMEN_MENSUAL_IA",
        "2_RADAR_ACTIVO_IA",
        "3_REGISTRO_MAESTRO",
        "4_RANKING_MONEDAS",
        "5_AUDITORIA_SETUPS",
    }
    if not required_sheets.issubset(set(wb.sheetnames)):
      wb = _crear_libro_base_desde_cero()
  else:
    wb = _crear_libro_base_desde_cero()

  ws_res = wb["1_RESUMEN_MENSUAL_IA"]
  ws_rad = wb["2_RADAR_ACTIVO_IA"]
  ws_reg = wb["3_REGISTRO_MAESTRO"]
  ws_mon = wb["4_RANKING_MONEDAS"]
  ws_aud = wb["5_AUDITORIA_SETUPS"]

  act_list = reporte_ia.get("senales_activas_evaluadas", [])
  ws_rad["A2"] = (
      f"Diagnóstico Global IA ({reporte_ia.get('actualizado_art', '')}): "
      f"{reporte_ia.get('diagnostico_global', '')}"
  )
  max_rad_rows = max(45, ws_rad.max_row - 4)
  for idx in range(max_rad_rows):
    r = 5 + idx
    if idx < len(act_list):
      a = act_list[idx]
      ws_rad.cell(r, 1).value = a["ticker"]
      ws_rad.cell(r, 2).value = a["etapa_actual"]
      c_bl = ws_rad.cell(r, 3, round(float(a["blindaje_pct"]) / 100.0, 4))
      c_bl.number_format = "0.0%"
      c_pi = ws_rad.cell(r, 4, float(a["precio_inicio"]))
      c_pa = ws_rad.cell(r, 5, float(a["precio_actual"]))
      c_pi.number_format = "$#,##0.00000"
      c_pa.number_format = "$#,##0.00000"
      c_vr = ws_rad.cell(r, 6, f"=IF(D{r}>0,(E{r}-D{r})/D{r},0)")
      c_vr.number_format = "+0.00%;-0.00%;0.00%"
      ws_rad.cell(r, 7).value = a["estructura_1d"]
      ws_rad.cell(r, 8).value = a["fib_tag"]
      c_st = ws_rad.cell(r, 9, round(float(a["stop_sugerido_pct"]) / 100.0, 4))
      c_st.number_format = "0.0%"
      ws_rad.cell(r, 10).value = a["accion_matriz"]
      ws_rad.cell(r, 11).value = a["dictamen_ia"]
    else:
      for c_i in range(1, 12):
        ws_rad.cell(r, c_i).value = None

  registros_ord = sorted(
      hist_comp.values(),
      key=lambda x: (x.get("fecha_deteccion", ""), x.get("etapa_max", 1)),
  )
  filas_dedup = {}
  for reg in registros_ord:
    fecha = str(
        reg.get("fecha_deteccion") or ahora_art().strftime("%Y-%m-%d")
    )[:10].strip()
    moneda = (
        str(
            reg.get("ticker")
            or (
                reg.get("symbol", "")[:-4]
                if str(reg.get("symbol", "")).endswith("USDT")
                else reg.get("symbol", "")
            )
        )
        .strip()
        .upper()
    )
    if not moneda or not fecha or re.match(r"^\d+(\.\d+)?$", moneda):
      continue
    fecha_dt = _parsear_fecha_excel(fecha)
    key = (fecha_dt.strftime("%Y-%m-%d"), moneda)
    p_ini = float(reg.get("precio_inicio") or 0.0)
    p_act = float(reg.get("precio_actual") or p_ini)
    p_max = float(reg.get("precio_max") or max(p_ini, p_act))
    if p_max < p_ini and p_ini > 0:
      p_max = p_ini
    max_dd = round(float(reg.get("max_dd_pct") or 0.0) / 100.0, 4)
    ret_24h = (
        round(float(reg["ret_24h_pct"]) / 100.0, 4)
        if reg.get("ret_24h_pct") is not None
        else None
    )
    ret_48h = (
        round(float(reg["ret_48h_pct"]) / 100.0, 4)
        if reg.get("ret_48h_pct") is not None
        else None
    )
    cat = _map_etapa_a_cat(reg.get("etiqueta_etapa", ""))
    etapa_lbl = str(
        reg.get("etiqueta_etapa") or f"{reg.get('etapa_max', 1)}⭐"
    )
    gain_pct = ((p_max - p_ini) / p_ini * 100.0) if p_ini > 0 else 0.0
    res_aud = str(reg.get("resultado_real") or "EN_MADURACION (<=3d)")
    if gain_pct >= 8.0:
      res_aud = "REBOTE_EXITOSO (>=+8%)"
    conf_txt = (
        f"SÍ ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)"
        if reg.get("en_confluencia")
        else "NO"
    )

    if key not in filas_dedup:
      filas_dedup[key] = {
          "fecha_dt": fecha_dt,
          "moneda": moneda,
          "cat": cat,
          "etapa_lbl": etapa_lbl,
          "p_ini": p_ini,
          "p_max": p_max,
          "max_dd": max_dd,
          "ret_24h": ret_24h,
          "ret_48h": ret_48h,
          "est_1d": reg.get("estructura_1d"),
          "fib_tag": reg.get("fib_tag"),
          "rsi_1h": reg.get("rsi_1h"),
          "res_aud": res_aud,
          "conf_txt": conf_txt,
          "prob": reg.get("probabilidad"),
          "vol_surge": reg.get("vol_surge"),
      }
    else:
      prev = filas_dedup[key]
      prev["p_max"] = max(prev["p_max"], p_max)
      prev["max_dd"] = min(prev["max_dd"], max_dd)
      if _map_etapa_a_cat(etapa_lbl) == "ROJA" or (
          prev["cat"] == "VERDE" and cat == "AMARILLA"
      ):
        prev["cat"] = cat
        prev["etapa_lbl"] = etapa_lbl
      if res_aud == "REBOTE_EXITOSO (>=+8%)":
        prev["res_aud"] = res_aud
      if conf_txt.startswith("SÍ"):
        prev["conf_txt"] = conf_txt

  claves_ord = sorted(filas_dedup.keys(), key=lambda k: (k[0], k[1]))
  last_r3 = max(5, 4 + len(claves_ord))
  if ws_reg.max_row > last_r3:
    ws_reg.delete_rows(last_r3 + 1, ws_reg.max_row - last_r3)

  hora_actual = ahora_art().strftime("%H:%M")
  for idx, k in enumerate(claves_ord, start=5):
    item = filas_dedup[k]
    p_ini = item["p_ini"]
    p_max = item["p_max"]
    ws_reg.cell(idx, 1).value = f'=IF(F{idx}="","",ROW()-4)'
    c_fec = ws_reg.cell(idx, 2, item["fecha_dt"])
    c_fec.number_format = "dd/mm/yyyy"
    ws_reg.cell(
        idx,
        3,
        f'=IF(B{idx}="","",IF(ISNUMBER(B{idx}),TEXT(B{idx},"yyyy-mm"),LEFT(B{idx},7)))',
    )
    ws_reg.cell(
        idx,
        4,
        f'=IF(C{idx}="","",C{idx}&" •'
        ' "&CHOOSE(VALUE(RIGHT(C{idx},2)),"Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"))',
    )
    ws_reg.cell(idx, 5).value = hora_actual
    ws_reg.cell(idx, 6).value = item["moneda"]
    ws_reg.cell(idx, 7).value = item["cat"]
    ws_reg.cell(idx, 8).value = item["etapa_lbl"]
    ws_reg.cell(idx, 9).value = p_ini if p_ini > 0 else None
    ws_reg.cell(idx, 10).value = 0.0
    ws_reg.cell(idx, 11).value = item["vol_surge"]
    ws_reg.cell(idx, 12).value = item["prob"]
    ws_reg.cell(idx, 13).value = "LATERAL"
    ws_reg.cell(idx, 14).value = p_max if p_max > 0 else None
    ws_reg.cell(
        idx,
        15,
        f'=IF(AND(ISNUMBER(I{idx}),ISNUMBER(N{idx}),I{idx}>0),(N{idx}-I{idx})/I{idx},0)',
    ).number_format = "+0.00%;-0.00%;0.00%"
    ws_reg.cell(idx, 16).value = item["max_dd"]
    ws_reg.cell(idx, 17).value = 0.0
    ws_reg.cell(idx, 18).value = (
        "SUBIÓ PRIMERO" if p_max > p_ini and item["max_dd"] > -0.01 else "LATERAL"
    )
    ws_reg.cell(idx, 19).value = item["ret_24h"]
    ws_reg.cell(idx, 20).value = item["ret_48h"]
    ws_reg.cell(idx, 21).value = item["est_1d"]
    ws_reg.cell(idx, 22).value = item["fib_tag"]
    ws_reg.cell(idx, 23).value = item["rsi_1h"]
    ws_reg.cell(idx, 24).value = item["res_aud"]
    ws_reg.cell(idx, 25).value = "SÍ (Pre-Exp)" if item["cat"] == "ROJA" else "NO"
    ws_reg.cell(idx, 26).value = "NO"
    ws_reg.cell(idx, 27).value = "Bot Cazador Táctico"
    ws_reg.cell(idx, 35).value = item["conf_txt"]

  ws_mon["A1"] = (
      "CAZADOR TÁCTICO • RANKING MAESTRO DE MONEDAS ÚNICAS (ACUMULADO HISTÓRICO)"
  )
  counts = Counter(k[1] for k in claves_ord)
  ranked_coins = sorted(counts.keys(), key=lambda c: (-counts[c], c))
  for idx in range(500):
    r = 5 + idx
    ws_mon.cell(r, 2).value = (
        ranked_coins[idx] if idx < len(ranked_coins) else None
    )

  _aplicar_formulas_leyes_excel(wb)
  _poblar_hoja_escapadas(wb, reporte_ia)

  total_unif = len(claves_ord)
  total_fmt = f"{total_unif:,}".replace(",", ".")

  fechas_reg = sorted(k[0] for k in claves_ord if k[0])
  if fechas_reg:
    try:
      f_ini_fmt = datetime.strptime(fechas_reg[0], "%Y-%m-%d").strftime(
          "%d/%m/%Y"
      )
    except ValueError:
      f_ini_fmt = fechas_reg[0]
    try:
      f_fin_fmt = datetime.strptime(fechas_reg[-1], "%Y-%m-%d").strftime(
          "%d/%m/%Y"
      )
    except ValueError:
      f_fin_fmt = fechas_reg[-1]
  else:
    f_ini_fmt = "-"
    f_fin_fmt = "-"

  ws_res["A2"] = (
      f"Consolidación automática de '3_REGISTRO_MAESTRO' ({total_fmt} señales"
      " únicas). Cambiá el período en B4 para inspeccionar cualquier mes en"
      " tiempo real."
  )
  ws_reg["A2"] = (
      f"Base única consolidada y deduplicada ({f_ini_fmt} al {f_fin_fmt} •"
      f" {total_fmt} señales únicas). Incluye columnas Ley 1 + Confluencia"
      " (AB:AJ) calculadas automáticamente."
  )

  if str(ws_aud.cell(13, 1).value or "").startswith("2. DISTRIBUCIÓN") and str(
      ws_aud.cell(14, 1).value or ""
  ).startswith("2. DISTRIBUCIÓN"):
    ws_aud.delete_rows(13, 1)

  ws_aud["A2"] = (
      "Combina la calibración oficial del bot (Tabla 1) con el conteo dinámico"
      f" en vivo sobre las {total_fmt} señales únicas del Registro Maestro."
  )
  ws_aud["A4"] = (
      f"1. CALIBRACIÓN ESTADÍSTICA DEL BOT ({total_fmt} SEÑALES ÚNICAS)"
  )
  ws_aud["A13"] = (
      f"2. DISTRIBUCIÓN DINÁMICA POR RESULTADO AUDITADO ({total_fmt} SEÑALES ÚNICAS)"
  )

  for r_a in range(14, min(30, ws_aud.max_row + 1)):
    lbl_a = str(ws_aud.cell(r_a, 1).value or "")
    if "GANADORA_OBJETIVO" in lbl_a or ">=+10%" in lbl_a:
      ws_aud.cell(
          r_a,
          2,
          f"=COUNTIFS('3_REGISTRO_MAESTRO'!$O$5:$O${last_r3},\">=0.10\")",
      )
      ws_aud.cell(
          r_a,
          3,
          f"=IF(COUNTA('3_REGISTRO_MAESTRO'!$F$5:$F${last_r3})=0,0,B{r_a}/COUNTA('3_REGISTRO_MAESTRO'!$F$5:$F${last_r3}))",
      )

  filas_set = reporte_ia.get("auditoria_por_etapa", []) + reporte_ia.get(
      "auditoria_por_estructura", []
  )
  for idx, st in enumerate(filas_set[:6]):
    r = 6 + idx
    ws_aud.cell(r, 1).value = st["categoria"]
    ws_aud.cell(r, 2).value = int(st["cantidad"])
    ws_aud.cell(r, 3).value = int(st["aciertos_6pct"])
    ws_aud.cell(r, 4).value = f"=IF(B{r}>0,C{r}/B{r},0)"
    ws_aud.cell(r, 5).value = round(
        float(st["max_gain_prom_pct"]) / 100.0, 4
    )
    ws_aud.cell(r, 6).value = round(
        float(st["dd_previo_mediano_pct"]) / 100.0, 4
    )
    ws_aud.cell(r, 7).value = round(float(st["stop_optimo_pct"]) / 100.0, 4)

  _autoajustar_columnas_excel(wb)

  wb.calculation.calcMode = "auto"
  wb.calculation.fullCalcOnLoad = True

  wb.save(EXCEL_TACTICO_FILE)
  if MAESTRO_BASE_FILE and MAESTRO_BASE_FILE != EXCEL_TACTICO_FILE:
    wb.save(MAESTRO_BASE_FILE)


# ==============================================================================
# GRÁFICOS Y TELEGRAM (CON BLINDAJE DE DESTINO Y LOG DE ERRORES)
# ==============================================================================
def generar_grafico_bloque(items, titulo_graf, subtitulo_graf, filename):
  if not items:
    return None
  sims = [
      f"[{'*' * i['estrellas'] if i['estrellas'] > 0 else '-'}]{i['base']}"
      for i in items
  ]
  probs = [i["probabilidad_pct"] for i in items]
  cols = [i["color_hex"] for i in items]
  ests = [i["estrellas"] for i in items]

  fig, ax = plt.subplots(figsize=(9.0, 4.3), facecolor="#0b132b")
  ax.set_facecolor("#0b132b")
  bars = ax.bar(sims, probs, color=cols, width=0.48, zorder=3)
  ax.grid(True, color="#1e293b", linewidth=0.8, zorder=1)
  ax.set_ylim(0, 122)
  for sp in ["top", "right", "left", "bottom"]:
    ax.spines[sp].set_visible(False)
  ax.tick_params(left=False, labelleft=False, bottom=False)
  ax.tick_params(axis="x", colors="white", labelsize=9.5)

  for bar, it, pr, col, est in zip(bars, items, probs, cols, ests):
    yv, xv = bar.get_height(), bar.get_x() + bar.get_width() / 2.0
    if est > 0:
      bar.set_edgecolor("#ffd700" if est >= 2 else "#ffffff")
      bar.set_linewidth(2.2)
      ax.text(
          xv,
          yv + 3.0,
          f"{'*' * est}\n{pr}%",
          ha="center",
          va="bottom",
          color="#ffd700" if est >= 2 else "#ffffff",
          fontweight="bold",
          fontsize=9,
      )
    else:
      ax.text(
          xv,
          yv + 2.5,
          f"{pr}%",
          ha="center",
          va="bottom",
          color=col,
          fontweight="bold",
          fontsize=8.5,
      )
    ax.plot(
        xv,
        max(yv / 2.0, 14),
        marker="o",
        markersize=17,
        markerfacecolor="#0f172a",
        markeredgecolor="#ffd700"
        if est >= 2
        else ("#ffffff" if est == 1 else col),
        markeredgewidth=2.0 if est > 0 else 1.5,
        zorder=4,
    )
    ax.text(
        xv,
        max(yv / 2.0, 14),
        it["base"][:5],
        ha="center",
        va="center",
        color="white",
        fontsize=6.5,
        fontweight="bold",
        zorder=5,
    )

  plt.title(
      titulo_graf,
      loc="left",
      color="#ffab00",
      fontsize=11,
      fontweight="bold",
      pad=12,
  )
  ax.text(
      0.0, 1.02, subtitulo_graf, transform=ax.transAxes, color="#94a3b8", fontsize=8.5
  )
  plt.tight_layout()
  plt.savefig(filename, dpi=300, facecolor=fig.get_facecolor())
  plt.close()
  return filename


def _dividir_mensaje_telegram(texto, limite=4000):
  texto = texto.strip()
  if len(texto) <= limite:
    return [texto]
  partes, bloque_act = [], ""
  for parrafo in texto.split("\n\n"):
    if len(bloque_act) + len(parrafo) + 2 <= limite:
      bloque_act = f"{bloque_act}\n\n{parrafo}".strip()
    else:
      if bloque_act:
        partes.append(bloque_act)
      bloque_act = parrafo[:limite]
  if bloque_act:
    partes.append(bloque_act)
  return partes


def enviar_texto_telegram(texto):
  if not TELEGRAM_BOT_TOKEN:
    print("❌ TELEGRAM_BOT_TOKEN vacío: no se puede enviar mensaje.")
    return False
  url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
  tid = (
      int(TELEGRAM_TOPIC_ID)
      if (TELEGRAM_TOPIC_ID.isdigit() and int(TELEGRAM_TOPIC_ID) > 1)
      else 4
  )
  enviado_ok = True
  for trozo in _dividir_mensaje_telegram(texto):
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": trozo,
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
        "message_thread_id": tid,
    }
    try:
      r = requests.post(url, json=payload, timeout=15).json()
      if not r.get("ok"):
        desc = str(r.get("description", ""))
        print(f"⚠️ Telegram sendMessage rechazado: {r}")
        if "thread not found" in desc.lower() and tid != 4:
          payload["message_thread_id"] = 4
          r = requests.post(url, json=payload, timeout=15).json()
        elif "can't parse entities" in desc.lower():
          payload.pop("parse_mode", None)
          r = requests.post(url, json=payload, timeout=15).json()
      if not r.get("ok"):
        enviado_ok = False
    except Exception as e:
      print(f"⚠️ Error Telegram sendMessage: {e}")
      enviado_ok = False
    time.sleep(0.5)
  return enviado_ok


def enviar_telegram_documento(doc_path, caption_text):
  if not TELEGRAM_BOT_TOKEN or not os.path.exists(doc_path):
    return False
  url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
  tid = (
      int(TELEGRAM_TOPIC_ID)
      if (TELEGRAM_TOPIC_ID.isdigit() and int(TELEGRAM_TOPIC_ID) > 1)
      else 4
  )
  payload = {
      "chat_id": TELEGRAM_CHAT_ID,
      "caption": caption_text[:1020],
      "parse_mode": "HTML",
      "message_thread_id": tid,
  }
  try:
    with open(doc_path, "rb") as doc:
      res = requests.post(
          url, data=payload, files={"document": doc}, timeout=45
      ).json()
      if not res.get("ok"):
        print(f"⚠️ Telegram sendDocument rechazado: {res}")
        if (
            "thread not found" in str(res.get("description", "")).lower()
            and tid != 4
        ):
          payload["message_thread_id"] = 4
          doc.seek(0)
          res = requests.post(
              url, data=payload, files={"document": doc}, timeout=45
          ).json()
      return bool(res.get("ok"))
  except Exception as e:
    print(f"❌ Error enviando documento Telegram: {e}")
    return False


def enviar_alerta_posta(al):
  sim, mkt, tec, etapa = al["base"], al["mkt"], al["tec"], al["etapa"]
  uid = int(time.time() * 1000) + random.randint(1, 9999)
  u_ia = f"{BASE_URL_NETLIFY}/?coin={sim}&price={mkt['precio_f']}&change={mkt['cambio_f']}&high={mkt['high_f']}&low={mkt['low_f']}&v={sim}_{uid}"
  u_tr = f"https://www.binance.com/es/trade/{sim}_USDT"
  conf_badge = (
      f" | 🔥 CONFLUENCIA ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)"
      if al.get("en_confluencia")
      else ""
  )
  prio_badge = (
      f" | 🎯 {al.get('accion_prioridad', 'OPERAR')}"
      f" ({al.get('prob_conv_est', 67.2)}%)"
  )
  rep_txt = f"Rep: {al.get('rep', 1)}{conf_badge}{prio_badge}"
  if etapa == 2:
    titulo = "🚨 <b>POSTA ETAPA 1 • AVANCE A AMARILLO (⭐⭐)</b>"
    desc = (
        f"destacada con ⭐ en Verde ({al['fecha_corta']} @"
        f" <code>{formatear_precio(al['p_ini'])}</code>) pasó el filtro"
        " Amarillo (<b>⭐⭐</b>)."
    )
  else:
    titulo = "🛡️ <b>CERTIFICADA IA ETAPA 1 ➔ 2 • CONFIRMADA ROJO (⭐⭐⭐)</b>"
    desc = (
        "superó el filtro técnico + Order Book + 6 Leyes y entra blindada a"
        " <b>Pre-Explosión</b>."
    )
  msg = (
      f"{titulo}\n📅 <code>{ahora_art().strftime('%Y-%m-%d %H:%M ART')}</code>\n\n⚡"
      f" <b>{sim}</b> ({rep_txt}) {desc}\n• <b>Actual:</b>"
      f" <code>{formatear_precio(al['p_act'])}</code>"
      f" (<b>{al['var_seq']:+.2f}%</b> vs inicio)\n• <b>Técnico:</b>"
      f" <code>{tec['estructura_1d']} | {tec.get('fib_tag', '')} | 1h:"
      f" {tec['var_1h']:+.2f}% | RSI: {tec['rsi_1h']}</code>\n•"
      f" <b>Certificación:</b> <i>{html.escape(al.get('motivo', ''))}</i>\n└"
      f' <a href="{html.escape(u_ia)}">📊 Resumen IA</a> | <a'
      f' href="{html.escape(u_tr)}">🔶 Tradear</a>'
  )
  enviar_texto_telegram(msg)


def enviar_bloque_posta(
    num_bloque, titulo_bloque, items, msg_vacio, dictamen=""
):
  fecha_str = ahora_art().strftime("%Y-%m-%d %H:%M ART")
  if not items:
    txt = (
        f"🔥 <b>CAZADOR TÁCTICO + 6 LEYES IA ({num_bloque}/3)</b>\n"
        f"{titulo_bloque}\n📅 <code>{fecha_str}</code>\n"
    )
    if dictamen:
      txt += f"🧠 <i>{html.escape(dictamen)}</i>\n"
    txt += f"\n⏳ <i>{html.escape(msg_vacio)}</i>"
    enviar_texto_telegram(txt)
    return

  fname = f"posta_bloque_{num_bloque}.png"
  generar_grafico_bloque(
      items,
      f"ETAPA 1 • CAZADOR TACTICO + 6 LEYES ({num_bloque}/3)",
      f"Fecha: {fecha_str} | Rep>=3+Escalada ({BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}%) | Confluencia ({BENCHMARK_CONVERSION['CONFLUENCIA_CAZADOR_PRE']}%)",
      fname,
  )

  msg = (
      f"🔥 <b>CAZADOR TÁCTICO + 6 LEYES IA ({num_bloque}/3)</b>\n"
      f"{titulo_bloque}\n📅 <code>{fecha_str}</code>\n"
  )
  if dictamen:
    msg += f"🧠 <i>{html.escape(dictamen)}</i>\n"
  msg += "\n"

  for it in items:
    sim, est = it["base"], int(it["estrellas"])
    uid = int(time.time() * 1000) + random.randint(1, 9999)
    u_ia = f"{BASE_URL_NETLIFY}/?coin={sim}&price={it['precio_f']}&change={it['cambio_f']}&high={it['high_f']}&low={it['low_f']}&v={sim}_{uid}"
    u_tr = f"https://www.binance.com/es/trade/{sim}_USDT"
    mot = html.escape(it.get("motivo_ia", ""))
    rep_b = int(it.get("rep_efectiva", 1))
    modo_b = it.get("modo_leyes", "")
    accion_b = it.get("accion_prioridad", "OBSERVAR")
    conv_b = it.get("prob_conv_est", 43.2)
    fib_b = it.get("fib_tag", "")
    conf_b = " | 🔥 CONFLUENCIA" if it.get("en_confluencia") else ""

    if est > 0:
      msg += (
          f"{'⭐'*est} <b>{sim} [Blindaje: {it['probabilidad_pct']}% |"
          f" Conv.Hist: {conv_b}% ({accion_b}) | Rep: {rep_b}{conf_b}]</b> |"
          f" Inicio ({it['fecha_corta']}):"
          f" <code>{formatear_precio(it['precio_inicio'])}</code> ➔ Actual:"
          f" <code>{formatear_precio(it['precio_f'])}</code>"
          f" (<b>{it['var_seq']:+.2f}%</b>)\n 📐 <code>{it['estructura_1d']}"
          f" | {fib_b} | 1h: {it['var_1h']:+.2f}% | RSI: {it['rsi_1h']} |"
          f" {modo_b}</code>\n"
      )
      if mot:
        msg += f" 💡 <i>{mot}</i>\n"
      msg += (
          f' └ <a href="{html.escape(u_ia)}">📊 Resumen IA</a> | <a'
          f' href="{html.escape(u_tr)}">🔶 Tradear</a>\n\n'
      )
    else:
      msg += (
          f"• <b>{sim}</b> (Prob: <b>{it['probabilidad_pct']}%</b> | Conv.Hist:"
          f" <b>{conv_b}%</b> [{accion_b}] | Rep: {rep_b}{conf_b}) | Actual:"
          f" <code>{formatear_precio(it['precio_f'])}</code> |"
          f" <b>{it['cambio_f']:+.2f}%</b>\n 📐 <code>{it['estructura_1d']}"
          f" | {fib_b} | 1h: {it['var_1h']:+.2f}% | RSI: {it['rsi_1h']}</code>\n"
          f' └ <a href="{html.escape(u_ia)}">📊 Resumen IA</a> | <a'
          f' href="{html.escape(u_tr)}">🔶 Tradear</a>\n\n'
      )

  if not TELEGRAM_BOT_TOKEN:
    if os.path.exists(fname):
      os.remove(fname)
    return

  url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto"
  tid = (
      int(TELEGRAM_TOPIC_ID)
      if (TELEGRAM_TOPIC_ID.isdigit() and int(TELEGRAM_TOPIC_ID) > 1)
      else 4
  )
  texto_limpio = msg.strip()
  cabe = len(texto_limpio) <= 1020

  try:
    for intento in range(3):
      try:
        pf = {"chat_id": TELEGRAM_CHAT_ID, "message_thread_id": tid}
        if cabe:
          pf.update({"caption": texto_limpio, "parse_mode": "HTML"})
        with open(fname, "rb") as ph:
          res = requests.post(
              url, data=pf, files={"photo": ph}, timeout=25
          ).json()
        if not res.get("ok"):
          print(
              f"⚠️ Telegram sendPhoto bloque {num_bloque} (intento {intento+1}):"
              f" {res}"
          )
          if (
              "thread not found" in str(res.get("description", "")).lower()
              and tid != 4
          ):
            pf["message_thread_id"] = 4
            ph.seek(0)
            res = requests.post(
                url, data=pf, files={"photo": ph}, timeout=25
            ).json()
        if res.get("ok"):
          if not cabe:
            enviar_texto_telegram(texto_limpio)
          return
      except Exception as e:
        print(f"⚠️ Error bloque {num_bloque} (intento {intento+1}): {e}")
      time.sleep(2)

    print(f"↪️ Enviando bloque {num_bloque} en modo texto de respaldo...")
    enviar_texto_telegram(texto_limpio)
  finally:
    if os.path.exists(fname):
      try:
        os.remove(fname)
      except Exception:
        pass


# ==============================================================================
# EJECUCIÓN PRINCIPAL UNIFICADA
# ==============================================================================
if __name__ == "__main__":
  print(
      "🔥 INICIANDO ETAPA 1 • CAZADOR TÁCTICO UNIFICADO + 6 LEYES +"
      f" CONFLUENCIA ({ahora_art().strftime('%H:%M:%S')} ART)..."
  )
  print(
      f"📡 Destino Telegram configurado -> Chat ID: {TELEGRAM_CHAT_ID} | Topic"
      f" ID: {TELEGRAM_TOPIC_ID} | Token OK: {bool(TELEGRAM_BOT_TOKEN)}"
  )
  s = crear_sesion_binance()
  activos, datos = obtener_datos_binance(s)
  if datos and activos:
    hist = cargar_historial()
    mapa_pre = cargar_mapa_pre_explosion()
    grupos, hist, dictamen, alertas, mapa_mkt = ejecutar_posta_colores(
        s, datos, activos, hist, mapa_pre
    )

    hist_comp = actualizar_historial_completo_tactico(
        s, hist, mapa_mkt, mapa_pre, grupos
    )
    reporte_ia = ejecutar_asistente_ia_tactico(
        hist_comp, grupos, mapa_pre, mapa_mkt
    )
    generar_excel_tactico(hist_comp, reporte_ia)

    print(
        f"📊 Resultados ciclo -> ROJO: {len(grupos['ROJO'])} | AMARILLO:"
        f" {len(grupos['AMARILLO'])} | VERDE: {len(grupos['VERDE'])} |"
        f" Alertas: {len(alertas)}"
    )

    for al in alertas:
      enviar_alerta_posta(al)
      time.sleep(1.5)

    enviar_bloque_posta(
        1,
        "🔴 <b>1. ROJO • CERTIFICADAS IA MODO 2 (⭐⭐⭐ ➔ PASA A ETAPA 2)</b>",
        grupos["ROJO"],
        "Ninguna moneda oculta completó aún la certificación Verde -> Amarillo ->"
        " Rojo con Rep>=3.",
        dictamen,
    )
    time.sleep(2)
    enviar_bloque_posta(
        2,
        "🟡 <b>2. AMARILLO • FILTRO DE EVOLUCIÓN / PRIORIDAD SEMANAL (⭐⭐)</b>",
        grupos["AMARILLO"],
        "Ninguna moneda destacada en Verde (⭐) pasó aún el filtro Amarillo.",
    )
    time.sleep(2)
    enviar_bloque_posta(
        3,
        "🟢 <b>3. VERDE • TOP 5 MODO 1 FUERA DEL RADAR (⭐)</b>",
        grupos["VERDE"],
        "Sin monedas ocultas limpias en Verde en este ciclo.",
    )

    hoy = ahora_art()
    hoy_str = hoy.strftime("%Y-%m-%d")
    es_manual = os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch"
    es_cierre = (
        hoy.hour == 23
        and hoy.minute >= 30
        and hist.get("ultimo_envio_excel") != hoy_str
    )
    if es_cierre or es_manual:
      time.sleep(1.5)
      aud_esc = reporte_ia.get("auditoria_escapadas") or {}
      esc_list = aud_esc.get("escapadas") or []
      esc_preview = (
          ", ".join(x["ticker"] for x in esc_list[:8]) if esc_list else "ninguna"
      )
      cap_xls = (
          f"📊 <b>Excel Histórico Cazador Táctico + 6 Leyes ({hoy_str}):</b>"
          f" {reporte_ia['total_senales_historicas']} señales auditadas | Captura"
          f" ganadoras: <code>{aud_esc.get('tasa_captura_pct', 0)}%</code>"
          f" ({aud_esc.get('escapadas_count', 0)} escapadas: {esc_preview}) |"
          f" Stop óptimo: <code>{reporte_ia['stop_optimo_sugerido_pct']}%</code>."
      )
      if (
          enviar_telegram_documento(EXCEL_TACTICO_FILE, cap_xls)
          and not es_manual
      ):
        hist["ultimo_envio_excel"] = hoy_str
        guardar_historial(hist)
  else:
    print("⚠️ No se pudieron obtener datos de mercado en este ciclo.")
    enviar_texto_telegram(
        "⚠️ <b>Cazador Táctico:</b> Binance no devolvió datos de mercado en"
        " este ciclo."
    )
