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
TELEGRAM_CHAT_ID = (
    f"-100{_raw_chat_id}"
    if (_raw_chat_id.isdigit() and not _raw_chat_id.startswith("-100"))
    else _raw_chat_id
)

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

DIAS_SEGUIMIENTO = 20  # Ley 5: Ventana máxima de maduración en Verde (20 días)
MODELOS_GEMINI_TACTICO = ["gemini-2.5-flash", "gemini-2.5-flash-lite"]

# ==============================================================================
# BENCHMARKS OFICIALES DE CONVERSIÓN A GANADORA (AUDITORÍA HISTÓRICA)
# ==============================================================================
BENCHMARK_CONVERSION = {
    "RECURRENCIA_3_MAS_ESCALADA": 69.8,  # Recurrencia >= 3 + Escalada de color
    "ESCALADA_COLOR_SI": 67.2,  # Escalada de color (Verde -> Amarillo/Rojo)
    "CONFLUENCIA_CAZADOR_PRE": (
        65.5
    ),  # Presencia simultánea en Cazador + Pre-Explosión
    "SOLO_PRE_EXPLOSION": 47.3,  # Detectada únicamente en Pre-Explosión
    "VERDE_INICIAL_TODAS": 43.2,  # Universo bruto Verde inicial
    "SIN_ESCALADA_NO": 20.6,  # Monedas estancadas sin escalar color
    "APARICION_SOLA_1": 6.5,  # Señal aislada de 1 sola aparición
}

# ==============================================================================
# PARÁMETROS OFICIALES DE LAS 6 LEYES (CALIBRADOS CON AUDITORÍA HISTÓRICA)
# ==============================================================================
LEYES_CONFIG = {
    # Ley 1: Filtro de Origen, Anti-Caída Libre y Anti-Falso Verde
    "CAIDA_24H_MAX_PCT": -4.0,  # Bloquea caídas abiertas en 24h
    "DD_MAX_VERDE_PCT": -3.5,  # Falso verde si cae primero <= -3.5%
    "DD_INVALIDACION_PCT": (
        -7.0
    ),  # Caída libre / ruptura fuerte (stop calibrado)
    "SUBIDA_MIN_LATERAL_PCT": 4.0,  # Evitar laterales muertos (< +4%)
    "RECURRENCIA_MIN_PASE": (
        3
    ),  # Ley 1 & 3: >= 3 apariciones + escalada (69.8% conv.)
    "DIST_MIN_1D_MIN_PCT": (
        2.0
    ),  # Debe tener piso confirmado (> +2% sobre mínimo 1d)
    "POS_RANGO_1D_MAX_VERDE": 65.0,  # No entrar extendido en techo (<= 65%)
    # Ley 2 & 3: Modos Operativos y Triple Validación Rojo
    "POS_RANGO_MIN_ROJO": 45.0,  # Compresión avanzada lista para romper
    "POS_RANGO_MAX_ROJO": 88.0,  # Evitar vela agotada tras pico
    "TOP_IA_PRESELECCION": 10,  # Paso 1 Modo 1: Asistente IA -> Top 10
    "TOP_FINAL_VERDE": 5,  # Paso 2 Modo 1: Segundo filtro -> Top 5 enfocadas
    "CUPO_MAX_MODO2": 3,  # Cupo máximo diario en Modo 2 (Rojo comprimido)
    # Ley 4 & 5: Ventanas Temporales y Rotación
    "VENTANA_VERDE_MAX_DIAS": 20,  # Maduración máxima en Verde (20 días)
    "VENTANA_AMARILLO_RECIENTE_DIAS": (
        4
    ),  # Prioridad A Semanal si escaló en <= 4 días
}

EXCL_RADAR = {
    "USDT",
    "USDC",
    "FDUSD",
    "DAI",
    "TUSD",
    "USDP",
    "EUR",
    "BUSD",
    "USD1",
    "AEUR",
    "EURI",
    "USDE",
    "RLUSD",
    "RWUSD",
    "XUSD",
    "BFUSD",
    "U",
    "USDG",
    "USDS",
    "PYUSD",
    "PAXG",
    "XAUT",
    "GBP",
    "TRY",
    "BRL",
    "ARS",
    "BTC",
    "ETH",
    "SOL",
    "ADA",
    "XRP",
    "DOGE",
    "TRX",
    "SHIB",
    "AVAX",
    "LINK",
    "BNB",
    "DOT",
    "NEAR",
    "SUI",
    "PEPE",
    "UNI",
    "HBAR",
    "FIL",
    "XLM",
    "ATOM",
    "ICP",
    "AAVE",
    "LTC",
    "BCH",
    "ETC",
    "APT",
    "ARB",
    "OP",
    "INJ",
    "RENDER",
    "TON",
    "SEI",
    "TIA",
    "STX",
    "IMX",
    "VET",
    "ALGO",
    "GRT",
    "THETA",
    "FTM",
    "RUNE",
    "MKR",
    "LDO",
    "QNT",
    "KAS",
    "TAO",
    "FET",
    "WIF",
    "BONK",
    "FLOKI",
    "ENA",
    "WLD",
    "ONDO",
    "JUP",
    "PYTH",
    "STRK",
    "ZK",
    "EIGEN",
}


def ahora_art():
  return datetime.now(TZ_ART)


def _parsear_fecha_excel(val):
  """Convierte cadenas 'YYYY-MM-DD', 'DD/MM/YYYY' o datetime en objetos datetime.date reales."""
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
# DEDUPLICACIÓN BLINDADA DE HISTORIAL (ELIMINA REPETICIONES DE JSON_LIVE)
# ==============================================================================
def _puntaje_calidad_registro(reg: dict) -> tuple:
  """Prioriza registros auditados reales frente a snapshots repetidos de JSON_LIVE."""
  origen = str(reg.get("origen") or reg.get("etiqueta_etapa") or "").upper()
  es_live = (
      1
      if (
          "JSON_LIVE" in origen
          or "ESTADO_ALERTAS_CRIPTO" in origen
          or "MONITOREO" in origen
      )
      else 0
  )
  et = int(reg.get("etapa_max") or 1)
  gain = float(reg.get("max_gain_pct") or 0.0)
  res = str(reg.get("resultado_real") or "").upper()
  tiene_res_final = (
      1
      if any(k in res for k in ("GANADORA", "REBOTE", "AVANCE", "INVALIDADA"))
      else 0
  )
  return (1 - es_live, et, tiene_res_final, round(gain, 4))


def deduplicar_historial_completo(hist_comp: dict) -> dict:
  """
    Garantiza exactamente 1 registro único por clave (TICKER_YYYY-MM-DD),
    conservando el precio inicial más temprano y el máximo alcanzado real.
    """
  if not isinstance(hist_comp, dict):
    return {}
  limpio = {}
  for raw_key, reg in hist_comp.items():
    if not isinstance(reg, dict):
      continue
    tk = str(reg.get("ticker") or raw_key.split("_")[0]).strip().upper()
    if tk.endswith("USDT") and len(tk) > 4:
      tk = tk[:-4]
    fec = str(reg.get("fecha_deteccion") or "")[:10]
    if not tk or len(fec) != 10:
      continue
    key = f"{tk}_{fec}"
    reg_norm = dict(reg)
    reg_norm["ticker"] = tk
    reg_norm["fecha_deteccion"] = fec

    if key not in limpio:
      limpio[key] = reg_norm
    else:
      prev = limpio[key]
      mejor = (
          reg_norm
          if _puntaje_calidad_registro(reg_norm)
          > _puntaje_calidad_registro(prev)
          else prev
      )
      otro = prev if mejor is reg_norm else reg_norm
      mejor["etapa_max"] = max(
          int(mejor.get("etapa_max") or 1), int(otro.get("etapa_max") or 1)
      )
      mejor["max_gain_pct"] = max(
          float(mejor.get("max_gain_pct") or 0.0),
          float(otro.get("max_gain_pct") or 0.0),
      )
      mejor["max_dd_pct"] = min(
          float(mejor.get("max_dd_pct") or 0.0),
          float(otro.get("max_dd_pct") or 0.0),
      )
      p_m = float(mejor.get("precio_max") or mejor.get("precio_inicial") or 0.0)
      p_o = float(otro.get("precio_max") or otro.get("precio_inicial") or 0.0)
      if p_o > p_m:
        mejor["precio_max"] = p_o
      limpio[key] = mejor
  return limpio


# ==============================================================================
# MOTOR DE CLASIFICACIÓN POR CONVERSIÓN HISTÓRICA (FILTRO DE PRIORIDAD)
# ==============================================================================
def evaluar_senal_prioridad(
    apariciones: int,
    escalada_color: bool,
    confluencia_cazador: bool,
    solo_pre_explosion: bool = False,
    es_verde_limpio: bool = False,
) -> dict:
  rep = max(1, int(apariciones or 1))

  if rep >= LEYES_CONFIG["RECURRENCIA_MIN_PASE"] and escalada_color:
    return {
        "accion": "PRIORIDAD_MAXIMA",
        "prioridad_rank": 6,
        "probabilidad_est": BENCHMARK_CONVERSION["RECURRENCIA_3_MAS_ESCALADA"],
        "motivo": (
            "Recurrencia >=3 + Escalada"
            f" ({BENCHMARK_CONVERSION['RECURRENCIA_3_MAS_ESCALADA']}%)"
        ),
    }

  if escalada_color:
    return {
        "accion": "OPERAR_ESCALADA",
        "prioridad_rank": 5,
        "probabilidad_est": BENCHMARK_CONVERSION["ESCALADA_COLOR_SI"],
        "motivo": (
            f"Escalada Color SÍ ({BENCHMARK_CONVERSION['ESCALADA_COLOR_SI']}%)"
        ),
    }

  if confluencia_cazador:
    return {
        "accion": "OPERAR_CONFLUENCIA",
        "prioridad_rank": 4,
        "probabilidad_est": BENCHMARK_CONVERSION["CONFLUENCIA_CAZADOR_PRE"],
        "motivo": (
            "Confluencia Cazador+Pre"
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
# CONFLUENCIA BIDIRECCIONAL CON PRE-EXPLOSIÓN (65.5% CONVERSIÓN HISTÓRICA)
# ==============================================================================
def cargar_mapa_pre_explosion():
  mapa_pre = {}
  if not os.path.exists(HISTORIAL_GANADORAS_FILE):
    return mapa_pre
  try:
    with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
      dg = json.load(f)
    if not isinstance(dg, dict):
      return mapa_pre

    for sym, info in (dg.get("registro_verdes") or {}).items():
      tk = (
          str(info.get("ticker") or (sym[:-4] if sym.endswith("USDT") else sym))
          .strip()
          .upper()
      )
      if not tk:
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
      }

    for fecha_d, lista_d in (dg.get("dias") or {}).items():
      if not isinstance(lista_d, list):
        continue
      for item in lista_d:
        tk = str(item.get("ticker") or item.get("base") or "").strip().upper()
        if not tk:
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
        }
  except Exception as e:
    print(f"⚠️ Error leyendo confluencia Pre-Explosión: {e}")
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
      base["historial_completo"] = deduplicar_historial_completo(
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
          max_dias = 7 if etapa == 3 else LEYES_CONFIG["VENTANA_VERDE_MAX_DIAS"]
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
    if isinstance(historial.get("historial_completo"), dict):
      historial["historial_completo"] = deduplicar_historial_completo(
          historial["historial_completo"]
      )
    with open(HISTORIAL_FILE, "w", encoding="utf-8") as f:
      json.dump(historial, f, ensure_ascii=False, indent=2)
  except Exception as e:
    print(f"⚠️ Error guardando historial: {e}")


# ==============================================================================
# REPARADOR Y LIMPIADOR INTEGRAL DE HISTORICO_CAZADOR_TACTICO.xlsx
# ==============================================================================
def limpiar_y_reparar_excel_tactico(filepath=EXCEL_TACTICO_FILE):
  """
    Repara y limpia todas las hojas de HISTORICO_CAZADOR_TACTICO.xlsx sin tocar
    la estructura ni los parámetros de las 6 Leyes:
    1) Deduplica 3_REGISTRO_MAESTRO por (Fecha, Moneda) eliminando repeticiones JSON_LIVE.
    2) Corrige fórmulas incompatibles (_xludf.AGGREGATE -> MINIFS/MAXIFS) y criterios >=0.08.
    3) Vincula dinámicamente 4_RANKING_MONEDAS!D a '1_RESUMEN_MENSUAL_IA'!$B$4.
    4) Corrige 5_AUDITORIA_SETUPS (filas duplicadas 11-14 y totales).
    5) Corrige 6_FILTRO_POTENCIAL_VERDE (embudo excluyente = 100% y columna Rebote >= +8%).
    """
  if not os.path.exists(filepath):
    return False

  wb = openpyxl.load_workbook(filepath, data_only=False)
  wb_val = openpyxl.load_workbook(filepath, data_only=True)

  if "3_REGISTRO_MAESTRO" not in wb.sheetnames:
    return False

  ws3 = wb["3_REGISTRO_MAESTRO"]
  ws3_v = wb_val["3_REGISTRO_MAESTRO"]

  # 1. Deduplicación estricta por (Fecha, Moneda)
  registros = {}
  for r in range(5, ws3.max_row + 1):
    fec = ws3.cell(r, 2).value
    mon = ws3.cell(r, 6).value
    if not fec or not mon:
      continue
    f_dt = _parsear_fecha_excel(fec)
    f_iso = f_dt.strftime("%Y-%m-%d")
    mon_u = str(mon).strip().upper()
    key = (f_iso, mon_u)

    row_vals = [ws3.cell(r, c).value for c in range(1, 38)]
    row_eval = [ws3_v.cell(r, c).value for c in range(1, 38)]

    cat = str(row_vals[6] or "VERDE").strip().upper()
    cat_rank = 3 if "ROJ" in cat else (2 if "AMAR" in cat else 1)
    origen = str(row_vals[26] or "")
    is_live = (
        1
        if (
            "JSON_LIVE" in str(row_vals[7] or "")
            or "estado_alertas_cripto" in origen
            or "MONITOREO" in str(row_vals[7] or "")
        )
        else 0
    )

    try:
      p_ini = float(row_vals[8] or 0.0)
    except Exception:
      p_ini = 0.0
    try:
      p_max = float(row_vals[13] or p_ini)
    except Exception:
      p_max = p_ini
    if p_max < p_ini and p_ini > 0:
      p_max = p_ini
    row_vals[13] = p_max

    gain = ((p_max - p_ini) / p_ini) if p_ini > 0 else 0.0
    score = (1 - is_live, cat_rank, round(gain, 6), -r)

    if key not in registros or score > registros[key][0]:
      registros[key] = (score, f_dt, row_vals, row_eval)

  filas_ordenadas = sorted(
      registros.values(),
      key=lambda x: (x[1], str(x[2][4] or "00:00"), str(x[2][5] or "")),
  )
  total_unicas = len(filas_ordenadas)
  last_r3 = max(5, 4 + total_unicas)

  # Limpiar filas sobrantes en 3_REGISTRO_MAESTRO
  if ws3.max_row > last_r3:
    ws3.delete_rows(last_r3 + 1, ws3.max_row - last_r3)

  ws3.cell(2, 1).value = (
      "Base única consolidada y deduplicada (09/10/2026 al"
      f" {ahora_art().strftime('%d/%m/%Y')} • {total_unicas:,} señales únicas)."
      " Incluye columnas Ley 1 + Confluencia (AB:AJ) calculadas"
      " automáticamente."
  ).replace(",", ".")

  # Reescribir filas limpias con fórmulas sincronizadas al rango exacto 5:last_r3
  for idx, (_, f_dt, rv, reval) in enumerate(filas_ordenadas, start=5):
    rv[0] = idx - 4
    rv[1] = datetime(f_dt.year, f_dt.month, f_dt.day)
    rv[2] = f_dt.strftime("%Y-%m")
    rv[14] = f"=IF(I{idx}>0,(N{idx}-I{idx})/I{idx},0)"
    rv[27] = (
        f'=IF(G{idx}="","",IF(OR(ISNUMBER(SEARCH("INVALIDADA",X{idx})),AND(ISNUMBER(P{idx}),P{idx}<=-0.07),AND(ISNUMBER(J{idx}),J{idx}<=-0.04,R{idx}="CAYÓ'
        ' PRIMERO")),"CAIDA_LIBRE","OK"))'
    )
    rv[28] = (
        f'=IF(G{idx}="","",IF(AB{idx}="CAIDA_LIBRE","FALSO_VERDE_CAIDA",IF(AND(G{idx}="VERDE",R{idx}="CAYÓ'
        ' PRIMERO",ISNUMBER(P{idx}),P{idx}<=-0.035),"FALSO_VERDE_CAE_1RO",IF(AND(G{idx}="VERDE",R{idx}="LATERAL",AND(ISNUMBER(O{idx}),O{idx}<0.04)),"FALSO_VERDE_LATERAL","NO_FALSO_VERDE"))))'
    )
    rv[29] = f'=IF(F{idx}="","",COUNTIF($F$5:$F${last_r3},F{idx}))'
    rv[30] = f'=IF(F{idx}="","",IF(AD{idx}>=3,"SI (>=3)","NO (<3)"))'
    rv[31] = (
        f'=IF(F{idx}="","",IF(COUNTIFS($F$5:$F${last_r3},F{idx},$G$5:$G${last_r3},"ROJA")>=1,"SI'
        f' (🟢->🟡->🔴)",IF(COUNTIFS($F$5:$F${last_r3},F{idx},$G$5:$G${last_r3},"AMARILLA")>=1,"PARCIAL'
        ' (🟢->🟡)","NO (SOLO VERDE)")))'
    )
    rv[32] = (
        f'=IF(G{idx}="","",IF(G{idx}<>"VERDE","OTRA_ETAPA'
        f' ("&G{idx}&")",IF(OR(AB{idx}="CAIDA_LIBRE",AC{idx}<>"NO_FALSO_VERDE"),"FALSO_VERDE'
        f' / DESCARTAR",IF(R{idx}="SUBIÓ PRIMERO","POTENCIAL_SUBIDA'
        ' (ALTA)","POTENCIAL_SUBIDA (MEDIO)"))))'
    )
    rv[33] = (
        f'=IF(G{idx}="","",IF(G{idx}<>"VERDE","NO_APLICA_ETAPA",IF(LEFT(AG{idx},11)="FALSO_VERDE","DESCARTADA_MALEZA",IF(AND(AD{idx}>=3,LEFT(AF{idx},2)="SI"),"APROBADA_A_PRE_EXPLOSION","RETENER_EN_CAZADOR"))))'
    )
    rv[35] = (
        f'=IF(G{idx}="","",IF(G{idx}<>"VERDE","Etapa "&G{idx}&" en embudo'
        f' interno Cazador",IF(AH{idx}="DESCARTADA_MALEZA","Bloqueada:'
        f' "&AC{idx},IF(AH{idx}="RETENER_EN_CAZADOR","Potencial limpio pero'
        ' falta Recurrencia >=3 o confirmación ROJA","Cumple Ley 1 completa'
        ' (Potencial + Rep>=3 + Escalada ROJA 69.8% conv.) -> Pasar a'
        ' Pre-Explosión"))))'
    )
    for c_i, val in enumerate(rv, start=1):
      ws3.cell(idx, c_i).value = val

  # Actualizar rangos $18084 -> $last_r3 en todas las hojas
  for sname in wb.sheetnames:
    ws = wb[sname]
    for r in range(1, ws.max_row + 1):
      for c in range(1, ws.max_column + 1):
        v = ws.cell(r, c).value
        if isinstance(v, str) and v.startswith("="):
          v_new = re.sub(r"\$18084\b", f"${last_r3}", v)
          v_new = v_new.replace('">=0.08"', '">="&0.08')
          ws.cell(r, c).value = v_new

  # 2. Reparar 1_RESUMEN_MENSUAL_IA
  if "1_RESUMEN_MENSUAL_IA" in wb.sheetnames:
    ws1 = wb["1_RESUMEN_MENSUAL_IA"]
    ws1.cell(2, 1).value = (
        f"Consolidación automática de '3_REGISTRO_MAESTRO' ({total_unicas:,}"
        " señales únicas). Cambiá el período en B4 para inspeccionar cualquier"
        " mes en tiempo real."
    ).replace(",", ".")

  # 3. Reparar 4_RANKING_MONEDAS (eliminar _xludf.AGGREGATE y vincular B4 dinámico)
  if "4_RANKING_MONEDAS" in wb.sheetnames:
    ws4 = wb["4_RANKING_MONEDAS"]
    for r in range(5, ws4.max_row + 1):
      mon = ws4.cell(r, 2).value
      if not mon:
        continue
      ws4.cell(r, 4).value = (
          f'=IF(B{r}="","",COUNTIFS(\'3_REGISTRO_MAESTRO\'!$F$5:$F${last_r3},B{r},\'3_REGISTRO_MAESTRO\'!$C$5:$C${last_r3},\'1_RESUMEN_MENSUAL_IA\'!$B$4))'
      )
      ws4.cell(r, 9).value = (
          f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(MINIFS(\'3_REGISTRO_MAESTRO\'!$B$5:$B${last_r3},\'3_REGISTRO_MAESTRO\'!$F$5:$F${last_r3},B{r}),""))'
      )
      ws4.cell(r, 10).value = (
          f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(MAXIFS(\'3_REGISTRO_MAESTRO\'!$B$5:$B${last_r3},\'3_REGISTRO_MAESTRO\'!$F$5:$F${last_r3},B{r}),""))'
      )
      ws4.cell(r, 11).value = (
          f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(MAXIFS(\'3_REGISTRO_MAESTRO\'!$O$5:$O${last_r3},\'3_REGISTRO_MAESTRO\'!$F$5:$F${last_r3},B{r}),0))'
      )
      ws4.cell(r, 12).value = (
          f'=IF(OR(B{r}="",C{r}=0),"",IFERROR(MINIFS(\'3_REGISTRO_MAESTRO\'!$P$5:$P${last_r3},\'3_REGISTRO_MAESTRO\'!$F$5:$F${last_r3},B{r}),0))'
      )

  # 4. Reparar 5_AUDITORIA_SETUPS (eliminar filas duplicadas 11 y 13)
  if "5_AUDITORIA_SETUPS" in wb.sheetnames:
    ws5 = wb["5_AUDITORIA_SETUPS"]
    ws5.cell(2, 1).value = (
        "Combina la calibración oficial del bot (Tabla 1) con el conteo"
        f" dinámico en vivo sobre las {total_unicas:,} señales únicas del"
        " Registro Maestro (Tabla 2)."
    ).replace(",", ".")
    if str(ws5.cell(13, 1).value or "").startswith("2. DISTRIBUCIÓN") and str(
        ws5.cell(14, 1).value or ""
    ).startswith("2. DISTRIBUCIÓN"):
      ws5.cell(14, 1).value = (
          "2. DISTRIBUCIÓN DINÁMICA POR RESULTADO AUDITADO (SOBRE TOTAL"
          f" UNIFICADO DE {total_unicas:,} SEÑALES)"
      ).replace(",", ".")
      ws5.delete_rows(13, 1)
    if (
        str(ws5.cell(11, 1).value or "") == "Tramo Alto 1d"
        and str(ws5.cell(12, 1).value or "") == "Tramo Alto 1d"
    ):
      ws5.delete_rows(11, 1)

  # 5. Reparar 6_FILTRO_POTENCIAL_VERDE (corregir embudo excluyente 100% y columna D)
  if "6_FILTRO_POTENCIAL_VERDE" in wb.sheetnames:
    ws6 = wb["6_FILTRO_POTENCIAL_VERDE"]
    ws6.cell(11, 1).value = (
        "TOTAL CONTROL EMBUDO EXCLUYENTE (Aprobada + Retener + Descartada)"
    )
    ws6.cell(11, 2).value = "=B6+B9+B10"
    ws6.cell(11, 3).value = "=C6+C9+C10"

  wb.save(filepath)
  return True
