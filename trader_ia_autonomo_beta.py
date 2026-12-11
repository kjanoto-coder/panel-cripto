#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA V6.7 (SINCRONIZADO CONTINUO — ENTRADA DIRECTA MATRIZ + CORTE AUTOMÁTICO CON RELEVO INMEDIATO)
- Mantiene intactas las ganancias cobradas, el historial de cierres, la bitácora y el aprendizaje acumulado.
- Obedece directamente la lista revisada del Asistente y Jefe (Mesa ROJO Pre-Explosión) sin trabas redundantes al arrancar.
- Si una posición entra en pérdida (<= -0.30% o pérdida de impulso), cierra automáticamente y rota al instante
  a la siguiente moneda candidata que el Asistente y Jefe ya tienen lista antes de subir.
- Opera de forma continua sin detenerse al cumplir o superar la meta semanal (sigue sumando).
- Registra automáticamente en bitácora y JSON/Excel cada mejora de versión y cada rotación por pérdida.
"""

import os
import re
import sys
import json
import glob
import time
import math
import html
import shutil
import traceback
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


def _env_str(name: str, default: str = "") -> str:
    val = os.getenv(name)
    return val.strip() if val is not None else default


def _env_bool(name: str, default: bool = False) -> bool:
    raw = os.getenv(name)
    if raw is None or not str(raw).strip():
        return default
    return str(raw).strip().lower() in ("1", "true", "si", "sí", "yes", "on")


def _env_int(name: str, default: int) -> int:
    raw = os.getenv(name)
    if raw is None or not str(raw).strip():
        return default
    try:
        return int(float(str(raw).strip()))
    except Exception:
        return default


def _env_float(name: str, default: float) -> float:
    raw = os.getenv(name)
    if raw is None or not str(raw).strip():
        return default
    try:
        return float(str(raw).strip().replace(",", "."))
    except Exception:
        return default


TZ_ART = timezone(timedelta(hours=-3))
VERSION_CODIGO = "BETA-6.7-SINCRONIZADO-RELEVO-INMEDIATO"
DESCRIPCION_MEJORA_V67 = (
    "V6.7: Sincronización directa con lista revisada del Asistente/Jefe (sin frenos redundantes al arrancar), "
    "corte automático ante pérdida con relevo inmediato a candidata lista antes de subir, "
    "operación continua sin detenerse tras cumplir o superar la meta, y registro persistente de mejoras."
)

TELEGRAM_BOT_TOKEN = (_env_str("TELEGRAM_BOT_TOKEN") or _env_str("TELEGRAM_TOKEN")).strip()
TELEGRAM_CHAT_ID = _env_str("TELEGRAM_CHAT_ID", "-1003937091631").strip()
TELEGRAM_TOPIC_ID = _env_str("TELEGRAM_TOPIC_ID", "18574").strip()

# Gestión segura de reinicio y rotación (NUNCA borra ganancias ni avances salvo orden manual explícita)
BORRAR_TODO_HISTORIAL_MANUAL = _env_bool("BORRAR_TODO_HISTORIAL_MANUAL", False)
ROTAR_POSICIONES_EN_PERDIDA_AL_INICIAR = _env_bool("ROTAR_POSICIONES_EN_PERDIDA_AL_INICIAR", True)
RESTAURAR_DESDE_RESPALDO_SI_VACIO = _env_bool("RESTAURAR_DESDE_RESPALDO_SI_VACIO", True)
SALDO_RECUPERADO_MANUAL_USD = _env_float("SALDO_RECUPERADO_MANUAL_USD", 0.0)
RESPALDAR_ESTADO_ANTERIOR = _env_bool("RESPALDAR_ESTADO_ANTERIOR", True)

# Ciclos separados: ejecución en vivo vs reporte al usuario
MODO_CONTINUO_VIVO = _env_bool("MODO_CONTINUO_VIVO", True)
SEGUNDOS_POLL_VIVO = max(1, _env_int("SEGUNDOS_POLL_VIVO", 5))
DURACION_SESION_MIN = max(1, _env_int("DURACION_SESION_MIN", 55))
INTERVALO_REPORTE_MIN = max(1, _env_int("INTERVALO_REPORTE_MIN", 10))
INTERVALO_EXCEL_MIN = max(1, _env_int("INTERVALO_EXCEL_MIN", 15))

ENVIAR_EXCEL_CADA_CORRIDA = _env_bool("ENVIAR_EXCEL_CADA_CORRIDA", False)
ENVIAR_EXCEL_AHORA = _env_bool("ENVIAR_EXCEL_AHORA", False)
ENVIAR_REPORTE_DIARIO = _env_bool("ENVIAR_REPORTE_DIARIO", False)

# Selección sincronizada: confiar en la lista ROJO revisada del Asistente y Jefe sin re-filtrar de más
SOLO_LISTA_REVISADA_MATRIZ = _env_bool("SOLO_LISTA_REVISADA_MATRIZ", True)
MAX_MONEDAS_MESA_ROJA = max(3, _env_int("MAX_MONEDAS_MESA_ROJA", 10))
VOLUMEN_MINIMO_USDT_24H = max(0.0, _env_float("VOLUMEN_MINIMO_USDT_24H", 350_000.0))
BLOQUEAR_ENTRADA_SIN_IMPULSO_5M = _env_bool("BLOQUEAR_ENTRADA_SIN_IMPULSO_5M", False)
RSI_5M_MINIMO_IMPULSO = _env_float("RSI_5M_MINIMO_IMPULSO", 35.0)
RSI_5M_MAXIMO_SOBRECOMPRA = _env_float("RSI_5M_MAXIMO_SOBRECOMPRA", 78.0)

# Confirmación técnica opcional (desactivada por defecto para que entre directo en candidatas listas del Asistente/Jefe)
EXIGIR_CONFIRMACION_TECNICA_ENTRADA = _env_bool("EXIGIR_CONFIRMACION_TECNICA_ENTRADA", False)
EXIGIR_MEDIAS_ALCISTAS_ENTRADA = _env_bool("EXIGIR_MEDIAS_ALCISTAS_ENTRADA", False)
EXIGIR_BOLLINGER_ENTRADA = _env_bool("EXIGIR_BOLLINGER_ENTRADA", False)

# Blindaje a +0.20% (breakeven real con comisiones) al superar umbral de avance
BLINDAJE_BREAKEVEN_ACT_PCT = _env_float("BLINDAJE_BREAKEVEN_ACT_PCT", 0.35)
BLINDAJE_PISO_REAL_PCT = _env_float("BLINDAJE_PISO_REAL_PCT", 0.20)

# Archivos de respaldo e historial
JSON_CEREBRO_CENTRAL = "cerebro_matriz_central.json"
JSON_ESTADO_CENTRAL = "estado_matriz_central.json"
JSON_POOL_VERDE = "historial_pool_verde.json"
EXCEL_AUDITORIA_PRE_EXP = "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v3.xlsx"
EXCEL_MATRIZ_MAESTRA = "MATRIZ_CENTRAL_MAESTRA.xlsx"
EXCEL_HISTORIAL_PREVIO = "AUDITORIA_SEMANAL_PRUEBA.xlsx"

# Archivos de estado y aprendizaje
JSON_ESTADO_BETA = "estado_trader_ia_autonomo_beta.json"
JSON_APRENDIZAJE_BETA = "aprendizaje_trader_ia_beta.json"
JSON_DIARIO_BETA = "reporte_diario_trader_ia_beta.json"
EXCEL_SALIDA_BETA = "TRADER_IA_AUTONOMO_BETA.xlsx"

# Capital y reglas operativas (nunca se detiene al cumplir o superar la meta)
CAPITAL_BASE_USD = _env_float("CAPITAL_BASE_USD", 3500.0)
META_SEMANAL_USD = _env_float("META_SEMANAL_USD", 600.0)
OPERACIONES_SEMANALES_META = max(1, _env_int("OPERACIONES_SEMANALES_META", 5))
DIAS_SPRINT_META = max(1, _env_int("DIAS_SPRINT_META", 5))
MAX_DIAS_MADURACION_VERDE = 7
REINVERTIR_GANANCIA_SEMANAL = _env_bool("REINVERTIR_GANANCIA_SEMANAL", True)

# Filtro anti-llegada-tarde (coherente con Var 24h < +12% de Pre-Explosión)
TECHO_CAMBIO_24H_ENTRADA_PCT = _env_float("TECHO_CAMBIO_24H_ENTRADA_PCT", 11.5)
PISO_CAMBIO_24H_ENTRADA_PCT = _env_float("PISO_CAMBIO_24H_ENTRADA_PCT", -12.0)
MAX_DIST_PRE_GATILLO_PCT = _env_float("MAX_DIST_PRE_GATILLO_PCT", 2.50)

# Regla de corte en contra blindada: máximo -0.30% desde entrada + rotación inmediata a candidata lista
TOPE_MAXIMO_CORTE_PERDIDA_PCT = 0.30
STOP_PERDIDA_AUTO_PCT = min(TOPE_MAXIMO_CORTE_PERDIDA_PCT, abs(_env_float("STOP_PERDIDA_AUTO_PCT", 0.30)))
CORTAR_SIN_IMPULSO_5M = _env_bool("CORTAR_SIN_IMPULSO_5M", True)

# Aprendizaje de errores para no repetir entradas con cortes seguidos (veto real tras 2 cortes)
PENALIZACION_POR_CORTE_MONEDA = _env_float("PENALIZACION_POR_CORTE_MONEDA", 8.0)
MAX_CORTES_ANTES_BLOQUEO_SPRINT = max(1, _env_int("MAX_CORTES_ANTES_BLOQUEO_SPRINT", 2))

# Parámetros de Salidas Escalonadas + Retroceso desde Pico
PISO_MINIMO_GANANCIA_NETA_PCT = _env_float("PISO_MINIMO_GANANCIA_NETA_PCT", 0.50)

ESCALON_1_PCT = _env_float("ESCALON_1_PCT", 2.5)
ESCALON_1_FRACCION = _env_float("ESCALON_1_FRACCION", 0.40)

ESCALON_2_PCT = _env_float("ESCALON_2_PCT", 5.5)
ESCALON_2_FRACCION = _env_float("ESCALON_2_FRACCION", 0.30)

TRAILING_ACTIVACION_PCT = _env_float("TRAILING_ACTIVACION_PCT", 0.80)
MAX_RETROCESO_PICO_PCT = min(0.30, abs(_env_float("MAX_RETROCESO_PICO_PCT", 0.30)))
CORREDOR_SUBIDA_ACTIVA_PCT = _env_float("CORREDOR_SUBIDA_ACTIVA_PCT", 8.0)
CORREDOR_TRAIL_PCT = _env_float("CORREDOR_TRAIL_PCT", 1.20)
CORREDOR_PISO_GARANTIZADO_PCT = _env_float("CORREDOR_PISO_GARANTIZADO_PCT", 4.50)

COOLDOWN_REENTRADA_MIN = max(0, _env_int("COOLDOWN_REENTRADA_MIN", 10))
HORAS_OBSERVACION_POST_CIERRE = max(1, _env_int("HORAS_OBSERVACION_POST_CIERRE", 24))

TP1_VERDES_PCT = _env_float("TP1_VERDES_PCT", 8.0)
TP2_VERDES_PCT = _env_float("TP2_VERDES_PCT", 15.0)

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX"
}

HTTP_SESSION = requests.Session()
HTTP_SESSION.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
CACHE_TECNICO_5M = {}
CACHE_TECNICO_1M = {}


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
        f = float(val)
        return f if math.isfinite(f) else default
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if m:
        try:
            f = float(m.group(0))
            return f if math.isfinite(f) else default
        except Exception:
            return default
    return default


def normalizar_pct_decimal(val) -> float:
    f = a_float(val, 0.0)
    if -0.5 <= f <= 0.5 and f != 0.0:
        return round(f * 100.0, 2)
    return round(f, 2)


def formatear_precio(p: float) -> str:
    if p is None or not math.isfinite(float(p)) or p <= 0:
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
    encontrados = [p for p in glob.glob(f"**/{nombre}", recursive=True) if "respaldo_reinicio_" not in p]
    if encontrados:
        encontrados.sort(key=lambda p: -os.path.getmtime(p))
        return encontrados[0]
    base_sin_ext = os.path.splitext(nombre)[0]
    alt = [p for p in glob.glob(f"**/{base_sin_ext}*.xlsx", recursive=True) if "respaldo_reinicio_" not in p]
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


def cargar_aprendizaje_con_respaldo() -> dict:
    """Carga el aprendizaje actual y, si está vacío tras un reset previo, intenta recuperarlo del último respaldo."""
    actual = cargar_json(JSON_APRENDIZAJE_BETA)
    tiene_datos_actual = bool(
        actual
        and (
            float(actual.get("pnl_cerrado_sprint_usd", 0.0)) != 0.0
            or len(actual.get("cierres_sprint") or []) > 0
            or len(actual.get("bitacora_perdidas_y_acciones") or []) > 0
            or len(actual.get("historial_mejoras_sistema") or []) > 0
        )
    )
    if tiene_datos_actual or (not RESTAURAR_DESDE_RESPALDO_SI_VACIO):
        return actual

    respaldos = glob.glob(f"**/respaldo_reinicio_*/{JSON_APRENDIZAJE_BETA}", recursive=True)
    respaldos.sort(key=lambda p: -os.path.getmtime(p))
    for rp in respaldos:
        try:
            with open(rp, "r", encoding="utf-8") as f:
                bak = json.load(f)
            if isinstance(bak, dict) and (
                float(bak.get("pnl_cerrado_sprint_usd", 0.0)) != 0.0
                or len(bak.get("cierres_sprint") or []) > 0
                or len(bak.get("bitacora_perdidas_y_acciones") or []) > 0
            ):
                if actual.get("posiciones_activas_sprint"):
                    bak["posiciones_activas_sprint"] = actual["posiciones_activas_sprint"]
                print(f"♻️ Estado previo recuperado automáticamente desde {rp} (Saldo cobrado: {float(bak.get('pnl_cerrado_sprint_usd', 0.0)):+.2f} USD)")
                return bak
        except Exception:
            continue
    return actual


def _escribir_json_atomico(ruta: str, payload: dict) -> None:
    tmp_ruta = f"{ruta}.tmp"
    with open(tmp_ruta, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp_ruta, ruta)


def registrar_mejora_en_historial(aprendizaje: dict, ts_art: str) -> bool:
    """Registra automáticamente cada nueva mejora del sistema sin duplicar versiones ya guardadas."""
    historial = list(aprendizaje.get("historial_mejoras_sistema") or [])
    ya_registrada = any(str(h.get("version") or "") == VERSION_CODIGO for h in historial)
    if ya_registrada:
        return False

    historial.append({
        "ts_art": ts_art,
        "version": VERSION_CODIGO,
        "mejora_aplicada": DESCRIPCION_MEJORA_V67,
        "reglas_activas": {
            "entrada_directa_lista_revisada": not EXIGIR_CONFIRMACION_TECNICA_ENTRADA,
            "corte_maximo_perdida_pct": STOP_PERDIDA_AUTO_PCT,
            "rotacion_inmediata_a_relevo": True,
            "operacion_continua_tras_meta": True,
            "blindaje_breakeven_pct": BLINDAJE_PISO_REAL_PCT,
            "salidas_escalonadas": f"{int(ESCALON_1_FRACCION*100)}/{int(ESCALON_2_FRACCION*100)}/{int(round((1-ESCALON_1_FRACCION-ESCALON_2_FRACCION)*100))}",
        },
    })
    aprendizaje["historial_mejoras_sistema"] = historial[-100:]
    return True


def debe_reiniciar_limpio(aprendizaje_previo: dict) -> bool:
    """Solo borra todo el historial si el usuario activa explícitamente BORRAR_TODO_HISTORIAL_MANUAL=true."""
    return bool(BORRAR_TODO_HISTORIAL_MANUAL)


def respaldar_y_reiniciar_archivos_sesion(sello_ts: str, ejecutar_reset: bool) -> None:
    if not ejecutar_reset:
        return
    if RESPALDAR_ESTADO_ANTERIOR:
        carpeta_bak = f"respaldo_reinicio_{sello_ts}"
        os.makedirs(carpeta_bak, exist_ok=True)
        for fn in [JSON_ESTADO_BETA, JSON_APRENDIZAJE_BETA, EXCEL_SALIDA_BETA]:
            ruta = buscar_archivo(fn)
            if ruta and os.path.exists(ruta):
                try:
                    shutil.copy2(ruta, os.path.join(carpeta_bak, os.path.basename(ruta)))
                except Exception:
                    pass


def extraer_dias_ventana(ventana_txt: str) -> float:
    if not ventana_txt:
        return 3.0
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", str(ventana_txt))]
    return max(nums) if nums else 3.0


def _http_get_json_con_reintento(url: str, params: dict | None = None, timeout: float = 4.0, reintentos: int = 2):
    for intento in range(reintentos):
        try:
            r = HTTP_SESSION.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
        except Exception:
            if intento < reintentos - 1:
                time.sleep(0.25 * (intento + 1))
    return None


def obtener_precios_spot() -> dict:
    tickers = []
    for url in [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr",
    ]:
        data = _http_get_json_con_reintento(url, timeout=4.5, reintentos=2)
        if isinstance(data, list) and data:
            tickers = data
            break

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
            bid = float(t.get("bidPrice", 0) or 0)
            ask = float(t.get("askPrice", 0) or 0)
            if not math.isfinite(precio) or precio <= 0:
                continue
            spread_pct = round(((ask - bid) / precio) * 100.0, 3) if (bid > 0 and ask > 0 and ask >= bid) else 0.0
            mapa[tk] = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "precio": precio,
                "spread_pct": spread_pct,
                "cambio_24h": round(a_float(t.get("priceChangePercent"), 0.0), 2),
                "vol_usdt": round(a_float(t.get("quoteVolume"), 0.0), 2),
            }
        except Exception:
            continue
    return mapa


def _calcular_sma(valores: list, periodo: int) -> float:
    if not valores:
        return 0.0
    sub = valores[-periodo:] if len(valores) >= periodo else valores
    return sum(sub) / float(len(sub))


def _calcular_ema(valores: list, periodo: int) -> float:
    if not valores:
        return 0.0
    k = 2.0 / (float(periodo) + 1.0)
    ema = valores[0]
    for v in valores[1:]:
        ema = (v * k) + (ema * (1.0 - k))
    return ema


def _calcular_rsi_wilder(closes: list, periodo: int = 14) -> float:
    if len(closes) < periodo + 1:
        return 50.0
    deltas = [closes[i] - closes[i - 1] for i in range(1, len(closes))]
    gan_prom = sum(max(0.0, d) for d in deltas[:periodo]) / float(periodo)
    per_prom = sum(max(0.0, -d) for d in deltas[:periodo]) / float(periodo)
    for d in deltas[periodo:]:
        gan_prom = ((gan_prom * (periodo - 1)) + max(0.0, d)) / float(periodo)
        per_prom = ((per_prom * (periodo - 1)) + max(0.0, -d)) / float(periodo)
    if per_prom == 0:
        return 100.0
    rs = gan_prom / per_prom
    return round(100.0 - (100.0 / (1.0 + rs)), 1)


def obtener_indicadores_5m(ticker: str, precio_actual: float) -> dict:
    ahora_ts = time.time()
    cached = CACHE_TECNICO_5M.get(ticker)
    if cached and (ahora_ts - cached["ts"] < 15.0):
        res = dict(cached["data"])
    else:
        closes = []
        volumes = []
        sym = f"{ticker}USDT"
        for base_url in [
            "https://api.binance.com/api/v3/klines",
            "https://data-api.binance.vision/api/v3/klines",
        ]:
            klines = _http_get_json_con_reintento(
                base_url,
                params={"symbol": sym, "interval": "5m", "limit": 105},
                timeout=4.0,
                reintentos=2,
            )
            if isinstance(klines, list) and len(klines) >= 20:
                closes = [float(k[4]) for k in klines if len(k) >= 6 and float(k[4]) > 0]
                volumes = [float(k[7]) for k in klines if len(k) >= 8]
                if len(closes) >= 20:
                    break

        if len(closes) >= 20:
            ventana_bb = closes[-20:]
            sma20 = sum(ventana_bb) / 20.0
            var = sum((c - sma20) ** 2 for c in ventana_bb) / 20.0
            std20 = math.sqrt(var)
            bb_upper = sma20 + (2.0 * std20)
            bb_lower = sma20 - (2.0 * std20)
            bb_ancho_pct = ((bb_upper - bb_lower) / sma20 * 100.0) if sma20 > 0 else 0.0

            ema7 = _calcular_ema(closes, 7)
            ma7 = _calcular_sma(closes, 7)
            ma25 = _calcular_sma(closes, 25)
            ma99 = _calcular_sma(closes, 99)

            ma7_prev = _calcular_sma(closes[:-2], 7) if len(closes) > 3 else ma7
            ma25_prev = _calcular_sma(closes[:-2], 25) if len(closes) > 3 else ma25
            ma99_prev = _calcular_sma(closes[:-2], 99) if len(closes) > 3 else ma99

            rsi14 = _calcular_rsi_wilder(closes, 14)

            vol_reciente = sum(volumes[-3:]) / 3.0 if len(volumes) >= 3 else 0.0
            vol_base = sum(volumes[-15:-3]) / 12.0 if len(volumes) >= 15 else vol_reciente
            vol_activo_5m = (vol_base <= 0) or (vol_reciente >= vol_base * 0.70)

            res = {
                "disponible": True,
                "bb_upper": bb_upper,
                "bb_mid": sma20,
                "bb_lower": bb_lower,
                "bb_ancho_pct": bb_ancho_pct,
                "ema7": ema7,
                "ma7": ma7,
                "ma25": ma25,
                "ma99": ma99,
                "ma7_subiendo": ma7 >= ma7_prev,
                "ma25_subiendo": ma25 >= ma25_prev,
                "ma99_subiendo": ma99 >= ma99_prev,
                "vol_activo_5m": vol_activo_5m,
                "rsi14": rsi14,
            }
            CACHE_TECNICO_5M[ticker] = {"ts": ahora_ts, "data": res}
        else:
            res = {
                "disponible": False,
                "bb_upper": precio_actual * 1.03,
                "bb_mid": precio_actual,
                "bb_lower": precio_actual * 0.97,
                "bb_ancho_pct": 6.0,
                "ema7": precio_actual,
                "ma7": precio_actual,
                "ma25": precio_actual,
                "ma99": precio_actual,
                "ma7_subiendo": True,
                "ma25_subiendo": True,
                "ma99_subiendo": True,
                "vol_activo_5m": False,
                "rsi14": 50.0,
            }

    p = precio_actual if precio_actual > 0 else res["bb_mid"]
    sobre_bb_sup = res["disponible"] and (p >= res["bb_upper"])
    sobre_ema7 = (not res["disponible"]) or (p >= res["ema7"])
    sobre_bb_mid = (not res["disponible"]) or (p >= res["bb_mid"])
    bajo_bb_mid = res["disponible"] and (p < res["bb_mid"])
    rsi = float(res["rsi14"])
    rsi_sano = (rsi >= RSI_5M_MINIMO_IMPULSO) and (rsi <= RSI_5M_MAXIMO_SOBRECOMPRA)

    ma7_v = float(res.get("ma7", p))
    ma25_v = float(res.get("ma25", p))
    ma99_v = float(res.get("ma99", p))
    medias_ordenadas_alcistas = (
        (not res["disponible"])
        or (
            ma7_v >= ma25_v
            and ma25_v >= ma99_v
            and bool(res.get("ma7_subiendo", True))
            and bool(res.get("ma25_subiendo", True))
            and bool(res.get("ma99_subiendo", True))
        )
    )
    bollinger_favorable = (
        (not res["disponible"])
        or ((not bajo_bb_mid) and rsi <= RSI_5M_MAXIMO_SOBRECOMPRA)
    )

    perdida_impulso_tecnica = res["disponible"] and (
        ((not sobre_ema7) and (not sobre_bb_mid) and (rsi < 52.0))
        or (rsi < 28.0 and (not sobre_bb_sup))
    )

    if sobre_bb_sup and rsi >= 75.0:
        lectura = f"IMPULSO_MAXIMO_BB_SUP (RSI {rsi:.0f})"
    elif sobre_bb_sup and rsi_sano:
        lectura = f"ROMPIENDO_BB_SUP (RSI {rsi:.0f})"
    elif sobre_ema7 and rsi_sano:
        lectura = f"IMPULSO_ACTIVO_EMA7 (RSI {rsi:.0f})"
    elif perdida_impulso_tecnica:
        lectura = f"PERDIDA_IMPULSO_5M (EMA7/BB/RSI {rsi:.0f})"
    elif rsi > RSI_5M_MAXIMO_SOBRECOMPRA:
        lectura = f"SOBRECOMPRA_5M (RSI {rsi:.0f})"
    elif sobre_ema7 and (not rsi_sano):
        lectura = f"SOBRE_EMA7_RSI_BAJO (RSI {rsi:.0f})"
    else:
        lectura = f"RESPIRANDO_BAJO_EMA7 (RSI {rsi:.0f})"

    res.update({
        "sobre_bb_sup": sobre_bb_sup,
        "sobre_ema7": sobre_ema7,
        "sobre_bb_mid": sobre_bb_mid,
        "rsi_sano": rsi_sano,
        "medias_ordenadas_alcistas": medias_ordenadas_alcistas,
        "bollinger_favorable": bollinger_favorable,
        "perdida_impulso_tecnica": perdida_impulso_tecnica,
        "lectura_tecnica": lectura,
    })
    return res


def obtener_indicadores_1m(ticker: str, precio_actual: float) -> dict:
    ahora_ts = time.time()
    cached = CACHE_TECNICO_1M.get(ticker)
    if cached and (ahora_ts - cached["ts"] < 10.0):
        res = dict(cached["data"])
    else:
        closes = []
        sym = f"{ticker}USDT"
        for base_url in [
            "https://api.binance.com/api/v3/klines",
            "https://data-api.binance.vision/api/v3/klines",
        ]:
            klines = _http_get_json_con_reintento(
                base_url,
                params={"symbol": sym, "interval": "1m", "limit": 30},
                timeout=4.0,
                reintentos=2,
            )
            if isinstance(klines, list) and len(klines) >= 10:
                closes = [float(k[4]) for k in klines if len(k) >= 5 and float(k[4]) > 0]
                if len(closes) >= 10:
                    break

        if len(closes) >= 10:
            ema7_1m = _calcular_ema(closes, 7)
            ult_vela_subio = closes[-1] >= closes[-2]
            res = {
                "disponible": True,
                "ema7_1m": ema7_1m,
                "ult_vela_subio": ult_vela_subio,
            }
            CACHE_TECNICO_1M[ticker] = {"ts": ahora_ts, "data": res}
        else:
            res = {
                "disponible": False,
                "ema7_1m": precio_actual,
                "ult_vela_subio": False,
            }

    p = precio_actual if precio_actual > 0 else float(res.get("ema7_1m", 0.0))
    sobre_ema7_1m = bool(res["disponible"]) and (p >= float(res.get("ema7_1m", p)))
    confirmado_1m = bool(res["disponible"]) and sobre_ema7_1m and bool(res.get("ult_vela_subio", False))
    res.update({
        "sobre_ema7_1m": sobre_ema7_1m,
        "confirmado_1m": confirmado_1m,
    })
    return res


def verificar_entrada_confirmada(cand: dict, ind_5m: dict, ind_1m: dict) -> tuple[bool, str]:
    v24 = float(cand.get("var_24h", 0.0) or 0.0)
    if v24 >= 12.0 or v24 > TECHO_CAMBIO_24H_ENTRADA_PCT:
        return False, f"FUERA_PRE_EXPLOSION_24H ({v24:+.2f}%)"
    spread = float(cand.get("spread_pct", 0.0) or 0.0)
    if spread > 0.35:
        return False, f"ASISTENTE_RECHAZA_SPREAD_ALTO ({spread:.2f}%)"
    if not EXIGIR_CONFIRMACION_TECNICA_ENTRADA:
        lec = ind_5m.get("lectura_tecnica", "LISTA_MATRIZ_PRE_SUBIDA")
        return True, f"PASE_DIRECTO_ASISTENTE_JEFE ({lec})"
    if not ind_5m.get("disponible") or not ind_1m.get("disponible"):
        return False, "ASISTENTE_RECHAZA_SIN_VELAS_VIVAS"
    if not ind_5m.get("vol_activo_5m", True):
        return False, "ASISTENTE_RECHAZA_SIN_VOLUMEN_5M"
    if BLOQUEAR_ENTRADA_SIN_IMPULSO_5M:
        if ind_5m.get("perdida_impulso_tecnica") or (not ind_5m.get("rsi_sano", True)):
            return False, f"ASISTENTE_RECHAZA_SIN_IMPULSO_5M ({ind_5m.get('lectura_tecnica', '')})"
    if EXIGIR_MEDIAS_ALCISTAS_ENTRADA and (not ind_5m.get("medias_ordenadas_alcistas", True)):
        return False, "ASISTENTE_RECHAZA_MEDIAS_MA7_MA25_MA99"
    if EXIGIR_BOLLINGER_ENTRADA and (not ind_5m.get("bollinger_favorable", True)):
        return False, "ASISTENTE_RECHAZA_BOLLINGER"
    if not ind_1m.get("confirmado_1m", True):
        return False, "ASISTENTE_RECHAZA_TIMING_1M"
    return True, f"ASISTENTE_APROBADO_1M_5M_MA_BOLL ({ind_5m.get('lectura_tecnica', '')})"


def cargar_matriz_central_maestra() -> list:
    ruta = buscar_archivo(EXCEL_MATRIZ_MAESTRA)
    if not ruta:
        return []
    resultados = []
    try:
        wb = openpyxl.load_workbook(ruta, data_only=True)
        for sname in wb.sheetnames:
            ws = wb[sname]
            headers = []
            start_r = 2
            for r in range(1, min(ws.max_row + 1, 8)):
                row_vals = [str(ws.cell(r, c).value or "").strip() for c in range(1, ws.max_column + 1)]
                if any(h.lower() in ("ticker", "moneda", "symbol", "par") for h in row_vals):
                    headers = [(c, row_vals[c - 1].lower()) for c in range(1, len(row_vals) + 1) if row_vals[c - 1]]
                    start_r = r + 1
                    break
            if not headers:
                continue

            def _find_col(keywords):
                for col_i, h_txt in headers:
                    if any(k in h_txt for k in keywords):
                        return col_i
                return None

            c_tk = _find_col(["ticker", "moneda", "symbol", "par"])
            c_score = _find_col(["score", "puntaje", "indice", "potencial", "rank"])
            c_var = _find_col(["24h", "var", "cambio", "%"])
            c_p = _find_col(["precio", "entrada", "gatillo", "ref"])
            c_estado = _find_col(["estado", "fase", "etapa", "embudo", "color"])

            for r in range(start_r, ws.max_row + 1):
                tk = normalizar_ticker(ws.cell(r, c_tk).value if c_tk else None)
                if not tk:
                    continue
                est_txt = str(ws.cell(r, c_estado).value or "").upper() if c_estado else "PRE_EXPLOSION"
                if any(bad in est_txt for bad in ("EXPLOTADA", "AGOTADA", "VETADA", "DESCARTADA", "AMARILLO", "VERDE")):
                    continue
                var24 = normalizar_pct_decimal(ws.cell(r, c_var).value if c_var else 0.0)
                if var24 >= 12.0:
                    continue
                sc = a_float(ws.cell(r, c_score).value if c_score else 80.0, 80.0)
                p_ref = a_float(ws.cell(r, c_p).value if c_p else 0.0, 0.0)
                resultados.append({
                    "ticker": tk,
                    "rank_orden": len(resultados) + 1,
                    "score": sc,
                    "var_24h": var24,
                    "precio_entrada": p_ref,
                    "tp1": 0.0,
                    "tp2": 0.0,
                    "detalle": f"MATRIZ_CENTRAL_MAESTRA [{sname}] {est_txt}".strip(),
                    "prioridad_fuente": 14,
                })
    except Exception:
        return []
    return resultados


def cargar_rojas_auditoria_pre_explosion() -> list:
    items_map = {}

    def _upsert(tk_raw, rank_ord, score_v, var24_v, p_ent_v, tp1_v, tp2_v, detalle_v, prior_base):
        tk = normalizar_ticker(tk_raw)
        if not tk:
            return
        var24 = normalizar_pct_decimal(var24_v)
        if var24 >= 12.0:
            return
        prev = items_map.get(tk)
        if not prev:
            items_map[tk] = {
                "ticker": tk,
                "rank_orden": int(rank_ord) if rank_ord else 99,
                "score": float(score_v if score_v is not None else 75.0),
                "var_24h": var24,
                "precio_entrada": float(p_ent_v or 0.0),
                "tp1": float(tp1_v or 0.0),
                "tp2": float(tp2_v or 0.0),
                "detalle": str(detalle_v or "ROJO Pre-Explosión"),
                "prioridad_fuente": int(prior_base),
            }
        else:
            prev["rank_orden"] = min(int(prev["rank_orden"]), int(rank_ord) if rank_ord else 99)
            prev["score"] = max(float(prev["score"]), float(score_v if score_v is not None else prev["score"]))
            prev["prioridad_fuente"] = max(int(prev["prioridad_fuente"]), int(prior_base))
            if not prev["precio_entrada"] and p_ent_v:
                prev["precio_entrada"] = float(p_ent_v)
            if not prev["tp1"] and tp1_v:
                prev["tp1"] = float(tp1_v)
            if not prev["tp2"] and tp2_v:
                prev["tp2"] = float(tp2_v)

    for m_item in cargar_matriz_central_maestra():
        _upsert(
            tk_raw=m_item["ticker"],
            rank_ord=m_item["rank_orden"],
            score_v=m_item["score"],
            var24_v=m_item["var_24h"],
            p_ent_v=m_item["precio_entrada"],
            tp1_v=m_item["tp1"],
            tp2_v=m_item["tp2"],
            detalle_v=m_item["detalle"],
            prior_base=m_item["prioridad_fuente"],
        )

    ruta = buscar_archivo(EXCEL_AUDITORIA_PRE_EXP)
    if ruta:
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True)

            if "0_TOP_OPERATIVO_MATRIZ" in wb.sheetnames:
                ws0 = wb["0_TOP_OPERATIVO_MATRIZ"]
                for r in range(5, ws0.max_row + 1):
                    tk = ws0.cell(r, 3).value
                    ruta_col = str(ws0.cell(r, 4).value or "").upper()
                    embudo = str(ws0.cell(r, 5).value or "").upper()
                    es_rojo = ("ROJO" in embudo) or (ruta_col.endswith("->🔴") and "AMARILLO" not in embudo)
                    if not es_rojo:
                        continue
                    rk10 = a_float(ws0.cell(r, 1).value, 99)
                    rk5_raw = ws0.cell(r, 2).value
                    rk5 = int(a_float(rk5_raw, 99)) if str(rk5_raw).strip().isdigit() else 99
                    eff_rk = rk5 if rk5 < 99 else (5 + int(rk10))
                    _upsert(
                        tk_raw=tk,
                        rank_ord=eff_rk,
                        score_v=ws0.cell(r, 7).value or ws0.cell(r, 8).value,
                        var24_v=ws0.cell(r, 13).value,
                        p_ent_v=ws0.cell(r, 10).value,
                        tp1_v=ws0.cell(r, 12).value,
                        tp2_v=None,
                        detalle_v=f"0_TOP_MATRIZ {ws0.cell(r, 6).value or ''}".strip(),
                        prior_base=12 if rk5 < 99 else 10,
                    )

            if "13_PRECISION_TRADER_ROJAS" in wb.sheetnames:
                ws13 = wb["13_PRECISION_TRADER_ROJAS"]
                for r in range(7, ws13.max_row + 1):
                    tk = ws13.cell(r, 2).value
                    rk = int(a_float(ws13.cell(r, 1).value, r - 5))
                    prec = a_float(ws13.cell(r, 11).value, 0.0) * 100.0
                    dec = str(ws13.cell(r, 12).value or "")
                    falta = str(ws13.cell(r, 13).value or "")
                    p_ent = a_float(ws13.cell(r, 14).value, 0.0)
                    tp1 = a_float(ws13.cell(r, 16).value, 0.0)
                    tp2 = a_float(ws13.cell(r, 17).value, 0.0)
                    _upsert(
                        tk_raw=tk,
                        rank_ord=rk,
                        score_v=max(50.0, prec),
                        var24_v=0.0,
                        p_ent_v=p_ent,
                        tp1_v=tp1,
                        tp2_v=tp2,
                        detalle_v=f"13_PRECISION_ROJAS #{rk} ({dec} | {falta})",
                        prior_base=9,
                    )

            if "17_PREGATILLO_5M_FUTURO" in wb.sheetnames:
                ws17 = wb["17_PREGATILLO_5M_FUTURO"]
                for r in range(5, ws17.max_row + 1):
                    tk = ws17.cell(r, 2).value
                    rk = int(a_float(ws17.cell(r, 1).value, r - 3))
                    p_ref = a_float(ws17.cell(r, 5).value, 0.0)
                    idx_pot = a_float(ws17.cell(r, 6).value, 65.0)
                    alin5 = str(ws17.cell(r, 8).value or "")
                    _upsert(
                        tk_raw=tk,
                        rank_ord=rk + 10,
                        score_v=idx_pot,
                        var24_v=0.0,
                        p_ent_v=p_ref,
                        tp1_v=0.0,
                        tp2_v=0.0,
                        detalle_v=f"17_PREGATILLO_5M #{rk} (5m {alin5})",
                        prior_base=8,
                    )
        except Exception:
            pass

    lista = list(items_map.values())
    lista.sort(key=lambda x: (-int(x["prioridad_fuente"]), int(x["rank_orden"]), -float(x["score"])))
    return lista[:MAX_MONEDAS_MESA_ROJA]


def _umbral_pct_desde_entrada(p_ent: float, p_objetivo_raw: float, pct_default: float) -> float:
    if p_ent > 0 and p_objetivo_raw and float(p_objetivo_raw) > p_ent:
        pct_calc = ((float(p_objetivo_raw) - p_ent) / p_ent) * 100.0
        if 0.5 <= pct_calc <= 40.0:
            return round(pct_calc, 2)
    return pct_default


def _clave_contexto_pase(pos_o_cand: dict) -> str:
    crit = str(pos_o_cand.get("criterio_decision") or "").upper()
    if "GATILLO INMEDIATO" in crit:
        tipo = "MATRIZ_GATILLO_INMEDIATO"
    elif "COMPRESIÓN" in crit or "COMPRESION" in crit or "P2" in crit:
        tipo = "MATRIZ_COMPRESION"
    elif "MATRIZ" in crit:
        tipo = "MATRIZ_PREGATILLO"
    elif "ETAPA 4" in crit:
        tipo = "JEFE_ETAPA_4"
    else:
        tipo = "PASE_REVISADO"

    var_24 = float(pos_o_cand.get("var_24h_entrada", pos_o_cand.get("var_24h", 0.0)) or 0.0)
    tramo_24 = (
        "24H_ALTA(>11.5%)"
        if var_24 > TECHO_CAMBIO_24H_ENTRADA_PCT
        else ("24H_TEMPRANA(<=11.5%)" if var_24 >= PISO_CAMBIO_24H_ENTRADA_PCT else "24H_BAJA(<-12%)")
    )
    return f"{tipo} | {tramo_24}"


def _construir_causa_perdida(
    trader: str,
    moneda: str,
    p_ent: float,
    p_max: float,
    p_sal: float,
    var_pct: float,
    pnl_usd: float,
    motivo_tecnico: str,
    atrib: str,
    var_24h: float,
) -> str:
    max_sub = round(((p_max - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
    return (
        f"{trader} entró en {moneda} @ {formatear_precio(p_ent)} (24h {var_24h:+.2f}%), "
        f"alcanzó pico {formatear_precio(p_max)} (+{max_sub:.2f}%) y salió @ {formatear_precio(p_sal)} "
        f"({var_pct:+.2f}% / {pnl_usd:+.2f} USD). Motivo: {motivo_tecnico} [{atrib}]."
    )


def _registrar_aprendizaje_error_y_moneda(
    aprendizaje: dict,
    pos: dict,
    evento_tipo: str,
    pnl_usd: float,
    motivo: str,
    ts_art: str,
    var_24h_actual: float = 0.0,
) -> dict:
    perfiles_pase = dict(aprendizaje.get("aprendizaje_pase_asistente_jefe") or {})
    perfiles_moneda = dict(aprendizaje.get("aprendizaje_por_moneda") or {})
    bitacora = list(aprendizaje.get("bitacora_perdidas_y_acciones") or [])

    ctx = _clave_contexto_pase(pos)
    tk = str(pos.get("ticker") or "")
    trader = str(pos.get("trader") or "")
    rank_ord = int(pos.get("rank_orden", 99) or 99)
    p_ent = float(pos.get("precio_entrada", 0.0) or 0.0)
    p_max = float(pos.get("precio_maximo", p_ent) or p_ent)
    p_sal = float(pos.get("precio_actual", p_ent) or p_ent)
    var_pct = round(((p_sal - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
    lec_5m = str(pos.get("lectura_tecnica_5m") or "")
    atrib = str(pos.get("culpable_probable") or "EN_REGLA")

    perf = perfiles_pase.get(ctx) or {
        "contexto": ctx,
        "cortes_contra": 0,
        "cierres_positivos": 0,
        "pnl_acum_usd": 0.0,
        "ajuste_score_pase": 0.0,
        "ultimas_monedas_corte": [],
        "ultima_leccion": "",
        "actualizado_art": ts_art,
    }
    perf["pnl_acum_usd"] = round(float(perf.get("pnl_acum_usd", 0.0)) + float(pnl_usd), 2)
    perf["actualizado_art"] = ts_art

    m_perf = perfiles_moneda.get(tk) or {
        "moneda": tk,
        "cortes_contra": 0,
        "cierres_positivos": 0,
        "pnl_acum_usd": 0.0,
        "penalizacion_score": 0.0,
        "ultimo_error": "",
        "regla_aprendida": "Sin errores previos",
        "actualizado_art": ts_art,
    }
    m_perf["pnl_acum_usd"] = round(float(m_perf.get("pnl_acum_usd", 0.0)) + float(pnl_usd), 2)
    m_perf["actualizado_art"] = ts_art

    causa_txt = _construir_causa_perdida(
        trader=trader,
        moneda=tk,
        p_ent=p_ent,
        p_max=p_max,
        p_sal=p_sal,
        var_pct=var_pct,
        pnl_usd=pnl_usd,
        motivo_tecnico=motivo,
        atrib=atrib,
        var_24h=var_24h_actual,
    )

    if evento_tipo == "CORTE" or float(pnl_usd) < 0:
        perf["cortes_contra"] = int(perf.get("cortes_contra", 0)) + 1
        perf["ajuste_score_pase"] = round(max(-15.0, float(perf.get("ajuste_score_pase", 0.0)) - 2.5), 2)
        ult = list(perf.get("ultimas_monedas_corte") or [])
        ult.append(f"{tk}(#{rank_ord},{pnl_usd:+.2f}$)")
        perf["ultimas_monedas_corte"] = ult[-6:]
        perf["ultima_leccion"] = (
            f"Corte en {tk} (#{rank_ord}, {pnl_usd:+.2f} USD) con {lec_5m or 'impulso débil'}: "
            f"corte rápido y rotación inmediata a candidata lista."
        )

        m_perf["cortes_contra"] = int(m_perf.get("cortes_contra", 0)) + 1
        m_perf["penalizacion_score"] = round(
            float(m_perf.get("penalizacion_score", 0.0)) - PENALIZACION_POR_CORTE_MONEDA,
            2,
        )
        m_perf["ultimo_error"] = causa_txt
        if int(m_perf["cortes_contra"]) >= MAX_CORTES_ANTES_BLOQUEO_SPRINT:
            m_perf["regla_aprendida"] = (
                f"VETADA tras {m_perf['cortes_contra']} cortes (máx {MAX_CORTES_ANTES_BLOQUEO_SPRINT}): "
                f"bloqueada para nuevas entradas y relevos en esta sesión."
            )
        else:
            m_perf["regla_aprendida"] = (
                f"Penalizada ({m_perf['penalizacion_score']:.1f} pts) tras {m_perf['cortes_contra']} corte(s): "
                f"prioridad reducida frente a otras candidatas listas."
            )

        bitacora.append({
            "ts_art": ts_art,
            "trader": trader,
            "moneda": tk,
            "evento": "CORTE_CON_PERDIDA",
            "atribucion": atrib,
            "precio_entrada": p_ent,
            "precio_maximo": p_max,
            "precio_salida": p_sal,
            "var_pct": var_pct,
            "pnl_usd": round(float(pnl_usd), 2),
            "lectura_5m": lec_5m,
            "causa_perdida_detallada": causa_txt,
            "aprendizaje_aplicado": m_perf["regla_aprendida"],
        })
    elif float(pnl_usd) > 0:
        perf["cierres_positivos"] = int(perf.get("cierres_positivos", 0)) + 1
        perf["ajuste_score_pase"] = round(min(10.0, float(perf.get("ajuste_score_pase", 0.0)) + 1.0), 2)
        perf["ultima_leccion"] = f"Cobro positivo en {tk} (#{rank_ord}, +{pnl_usd:.2f} USD): contexto '{ctx}' validado."

        m_perf["cierres_positivos"] = int(m_perf.get("cierres_positivos", 0)) + 1
        m_perf["penalizacion_score"] = round(min(0.0, float(m_perf.get("penalizacion_score", 0.0)) + 2.0), 2)
        m_perf["regla_aprendida"] = "Contexto favorable validado con ganancia."

    perfiles_pase[ctx] = perf
    if tk:
        perfiles_moneda[tk] = m_perf

    aprendizaje["aprendizaje_pase_asistente_jefe"] = perfiles_pase
    aprendizaje["aprendizaje_por_moneda"] = perfiles_moneda
    aprendizaje["bitacora_perdidas_y_acciones"] = bitacora[-250:]
    return m_perf


def evaluar_atribucion_trade(pos: dict, var_24h_actual: float = 0.0) -> dict:
    var_ent = float(pos.get("var_24h_entrada", var_24h_actual) or 0.0)
    dist_gat = float(pos.get("distancia_pre_gatillo_pct", 0.0) or 0.0)
    rank_ord = int(pos.get("rank_orden", 99) or 99)
    max_sub = float(pos.get("max_subida_pct", 0.0) or 0.0)
    pnl_vivo = float(pos.get("pnl_op_actual_usd", 0.0) or 0.0)
    var_pct = float(pos.get("var_vs_entrada_pct", 0.0) or 0.0)
    criterio = str(pos.get("criterio_decision", "") or "").upper()

    pase_sospechoso = (
        var_ent > TECHO_CAMBIO_24H_ENTRADA_PCT
        or var_ent < PISO_CAMBIO_24H_ENTRADA_PCT
        or abs(dist_gat) > MAX_DIST_PRE_GATILLO_PCT
        or rank_ord > 10
        or ("RESPALDO" in criterio and "MATRIZ" not in criterio and "PRE-EXPLOSION" not in criterio)
    )

    fallo_ejecucion_o_corte = (var_pct < 0.0 or pnl_vivo < 0.0) and (max_sub < TRAILING_ACTIVACION_PCT)

    if pase_sospechoso and (var_pct < 0.0 or pnl_vivo < 0.0):
        culpable = "PASE_ASISTENTE_JEFE"
        motivo = f"Pase/entrada con desvío (24h ent {var_ent:+.2f}%, gatillo {dist_gat:+.2f}%, rank #{rank_ord})"
    elif fallo_ejecucion_o_corte:
        culpable = "TRADER_EJECUCION"
        motivo = f"Trade sin arrancar (var {var_pct:+.2f}%, max +{max_sub:.2f}%, corte máx -{STOP_PERDIDA_AUTO_PCT:.2f}%)"
    else:
        culpable = "EN_REGLA"
        motivo = "Operación alineada con parámetros de entrada y salida"

    return {
        "culpable_probable": culpable,
        "diagnostico_atribucion": motivo,
        "var_24h_entrada": round(var_ent, 2),
        "distancia_pre_gatillo_pct": round(dist_gat, 2),
        "rank_orden": rank_ord,
    }


def evaluar_salidas_escalonadas(pos: dict, p_act: float, p_max: float, ind_5m: dict) -> dict:
    p_ent = float(pos["precio_entrada"])
    cap_inicial = float(pos.get("capital_inicial_usd") or pos.get("capital_usd") or 1166.67)
    cap_restante = float(pos.get("capital_restante_usd") if pos.get("capital_restante_usd") is not None else cap_inicial)
    frac_restante = float(pos.get("fraccion_restante") if pos.get("fraccion_restante") is not None else 1.0)
    deuda_slot_usd = round(float(pos.get("deuda_recuperacion_usd", 0.0) or 0.0), 2)

    t1_hecho = bool(pos.get("tramo_1_cobrado", False))
    t2_hecho = bool(pos.get("tramo_2_cobrado", False))

    esc1_pct = _umbral_pct_desde_entrada(p_ent, pos.get("tp1_orden", 0.0), ESCALON_1_PCT)
    esc2_pct = _umbral_pct_desde_entrada(p_ent, pos.get("tp2_orden", 0.0), ESCALON_2_PCT)
    if esc2_pct <= esc1_pct:
        esc2_pct = round(max(ESCALON_2_PCT, esc1_pct + 2.5), 2)

    var_exacta_pct = ((p_act - p_ent) / p_ent) * 100.0 if p_ent > 0 else 0.0
    var_pct = round(var_exacta_pct, 2)
    max_subida_pct = round(((p_max - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
    retroceso_pico_pct = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0

    limite_corte_contra_pct = min(TOPE_MAXIMO_CORTE_PERDIDA_PCT, abs(float(STOP_PERDIDA_AUTO_PCT)))
    stop_corte_contra_p = round(p_ent * (1.0 - (limite_corte_contra_pct / 100.0)), 8)
    blindaje_be_p = round(p_ent * (1.0 + (BLINDAJE_PISO_REAL_PCT / 100.0)), 8)

    if (not t1_hecho) and max_subida_pct >= BLINDAJE_BREAKEVEN_ACT_PCT and p_act <= blindaje_be_p and cap_restante > 0:
        pnl_be = round(cap_restante * (var_exacta_pct / 100.0), 2)
        return {
            "accion": "CIERRE_TOTAL_RESTANTE",
            "tramo_num": 3,
            "porcentaje_tramo": int(round(frac_restante * 100)),
            "capital_a_cerrar": cap_restante,
            "pnl_a_cerrar": pnl_be,
            "fraccion_vendida": frac_restante,
            "motivo": f"BLINDAJE_BREAKEVEN_+{BLINDAJE_PISO_REAL_PCT:.2f}% ({var_pct:+.2f}% | Pico +{max_subida_pct:.2f}%)",
            "precio_stop_dinamico": blindaje_be_p,
            "retroceso_actual_pico_pct": retroceso_pico_pct,
            "fase_tramo": "BLINDAJE_PERDIDA_0",
            "plan_salida_txt": "",
        }

    # Si está en pérdida (<= -0.30% o pérdida de impulso en contra), corta al instante y rota a candidata lista
    if (not t1_hecho) and max_subida_pct < TRAILING_ACTIVACION_PCT:
        cayo_limite_corte = var_exacta_pct <= -limite_corte_contra_pct
        cayo_impulso_5m = (
            CORTAR_SIN_IMPULSO_5M
            and var_exacta_pct <= -0.15
            and bool(ind_5m.get("perdida_impulso_tecnica"))
        )
        if (cayo_limite_corte or cayo_impulso_5m) and cap_restante > 0:
            pnl_corte = round(cap_restante * (var_exacta_pct / 100.0), 2)
            motivo_corte = (
                f"CORTE_AUTO_MAX_-{limite_corte_contra_pct:.2f}% ({var_pct:+.2f}% | Cambio inmediato a candidata lista)"
                if cayo_limite_corte
                else f"CORTE_AUTO_IMPULSO_5M ({var_pct:+.2f}% | {ind_5m.get('lectura_tecnica', '')})"
            )
            return {
                "accion": "CORTE_PERDIDA_ROTACION",
                "tramo_num": 0,
                "porcentaje_tramo": int(round(frac_restante * 100)),
                "capital_a_cerrar": cap_restante,
                "pnl_a_cerrar": pnl_corte,
                "fraccion_vendida": frac_restante,
                "motivo": motivo_corte,
                "precio_stop_dinamico": stop_corte_contra_p,
                "retroceso_actual_pico_pct": retroceso_pico_pct,
                "fase_tramo": "CORTE_Y_RELEVO",
                "plan_salida_txt": "",
            }

    trail_pct_activo = CORREDOR_TRAIL_PCT if (t2_hecho and max_subida_pct >= CORREDOR_SUBIDA_ACTIVA_PCT) else MAX_RETROCESO_PICO_PCT

    if t2_hecho:
        piso_pct_garantizado = max(2.80, CORREDOR_PISO_GARANTIZADO_PCT) if max_subida_pct >= CORREDOR_SUBIDA_ACTIVA_PCT else 2.80
        fase_tramo = "CORREDOR_LIBRE_30%"
    elif t1_hecho:
        piso_pct_garantizado = PISO_MINIMO_GANANCIA_NETA_PCT
        fase_tramo = "TRAMO_2+3_ACTIVOS (60%)"
    else:
        piso_pct_garantizado = PISO_MINIMO_GANANCIA_NETA_PCT
        fase_tramo = "TRAMO_1+2+3_COMPLETO (100%)"

    piso_garantizado_p = round(p_ent * (1.0 + piso_pct_garantizado / 100.0), 8)

    if (not t1_hecho) and var_exacta_pct >= esc1_pct:
        cap_cobrar = min(round(cap_inicial * ESCALON_1_FRACCION, 2), cap_restante)
        pnl_parcial = round(cap_cobrar * (var_exacta_pct / 100.0), 2)
        if cap_cobrar > 0 and var_exacta_pct > 0:
            return {
                "accion": "COBRO_PARCIAL_1",
                "tramo_num": 1,
                "porcentaje_tramo": int(ESCALON_1_FRACCION * 100),
                "capital_a_cerrar": cap_cobrar,
                "pnl_a_cerrar": pnl_parcial,
                "fraccion_vendida": ESCALON_1_FRACCION,
                "motivo": f"PARCIAL 1/3 (40% en +{var_pct:.2f}% >= +{esc1_pct:.2f}%) | Piso resto a +0.50%",
                "precio_stop_dinamico": round(p_ent * (1.0 + PISO_MINIMO_GANANCIA_NETA_PCT / 100.0), 8),
                "retroceso_actual_pico_pct": retroceso_pico_pct,
                "fase_tramo": "TRAMO_2+3_ACTIVOS (60%)",
                "plan_salida_txt": "",
            }

    if t1_hecho and (not t2_hecho) and var_exacta_pct >= esc2_pct:
        cap_cobrar = min(round(cap_inicial * ESCALON_2_FRACCION, 2), cap_restante)
        pnl_parcial = round(cap_cobrar * (var_exacta_pct / 100.0), 2)
        if cap_cobrar > 0 and var_exacta_pct > 0:
            return {
                "accion": "COBRO_PARCIAL_2",
                "tramo_num": 2,
                "porcentaje_tramo": int(ESCALON_2_FRACCION * 100),
                "capital_a_cerrar": cap_cobrar,
                "pnl_a_cerrar": pnl_parcial,
                "fraccion_vendida": ESCALON_2_FRACCION,
                "motivo": f"PARCIAL 2/3 (30% en +{var_pct:.2f}% >= +{esc2_pct:.2f}%) | Corredor 30% con retroceso máx -{trail_pct_activo:.2f}%",
                "precio_stop_dinamico": round(p_ent * 1.028, 8),
                "retroceso_actual_pico_pct": retroceso_pico_pct,
                "fase_tramo": "CORREDOR_LIBRE_30%",
                "plan_salida_txt": "",
            }

    if max_subida_pct < TRAILING_ACTIVACION_PCT:
        rec_txt = f" | A recuperar: +{deuda_slot_usd:.2f} USD" if deuda_slot_usd > 0 else ""
        stop_vigente_txt = (
            f"Blindaje +{BLINDAJE_PISO_REAL_PCT:.2f}% ({formatear_precio(blindaje_be_p)})"
            if (not t1_hecho and max_subida_pct >= BLINDAJE_BREAKEVEN_ACT_PCT)
            else f"Corte máx -{limite_corte_contra_pct:.2f}% ({formatear_precio(stop_corte_contra_p)})"
        )
        plan_txt = (
            f"{stop_vigente_txt} | "
            f"1er cobro 40% en +{esc1_pct:.2f}% ({formatear_precio(p_ent * (1.0 + esc1_pct / 100.0))}) | "
            f"{ind_5m['lectura_tecnica']}{rec_txt}"
        )
        return {
            "accion": "MANTENER",
            "precio_stop_dinamico": blindaje_be_p if (not t1_hecho and max_subida_pct >= BLINDAJE_BREAKEVEN_ACT_PCT) else stop_corte_contra_p,
            "retroceso_actual_pico_pct": retroceso_pico_pct,
            "fase_tramo": fase_tramo,
            "plan_salida_txt": plan_txt,
        }

    stop_retroceso_p = round(p_max * (1.0 - (trail_pct_activo / 100.0)), 8)
    stop_efectivo_p = max(piso_garantizado_p, stop_retroceso_p)

    cayo_desde_pico = (retroceso_pico_pct <= -trail_pct_activo) and (var_exacta_pct >= piso_pct_garantizado)
    quiebre_impulso_5m = (
        bool(ind_5m.get("perdida_impulso_tecnica"))
        and retroceso_pico_pct <= -min(0.30, trail_pct_activo)
        and var_exacta_pct >= piso_pct_garantizado
    )
    toco_piso_blindado = t1_hecho and (p_act <= piso_garantizado_p) and (var_exacta_pct >= piso_pct_garantizado)

    if (cayo_desde_pico or quiebre_impulso_5m or toco_piso_blindado) and cap_restante > 0 and var_exacta_pct >= piso_pct_garantizado:
        pnl_final = round(cap_restante * (var_exacta_pct / 100.0), 2)
        pct_rest_int = int(round(frac_restante * 100))
        if cayo_desde_pico:
            razon = f"RETROCESO_MAX_-{trail_pct_activo:.2f}%_DESDE_PICO ({retroceso_pico_pct:.2f}%)"
        elif quiebre_impulso_5m:
            razon = f"PERDIDA_IMPULSO_5M ({ind_5m['lectura_tecnica']} | {retroceso_pico_pct:.2f}% desde pico)"
        else:
            razon = f"PISO_BLINDADO_ASEGURADO (+{piso_pct_garantizado:.2f}%)"

        return {
            "accion": "CIERRE_TOTAL_RESTANTE",
            "tramo_num": 3,
            "porcentaje_tramo": pct_rest_int,
            "capital_a_cerrar": cap_restante,
            "pnl_a_cerrar": pnl_final,
            "fraccion_vendida": frac_restante,
            "motivo": f"CIERRE FINAL ({pct_rest_int}% en +{var_pct:.2f}% | Pico +{max_subida_pct:.2f}% | {razon})",
            "precio_stop_dinamico": stop_efectivo_p,
            "retroceso_actual_pico_pct": retroceso_pico_pct,
            "fase_tramo": "COMPLETADA_100%",
            "plan_salida_txt": "",
        }

    sig_objetivo = (
        f"1er cobro 40% @ {formatear_precio(p_ent * (1.0 + esc1_pct / 100.0))}"
        if not t1_hecho
        else (
            f"2do cobro 30% @ {formatear_precio(p_ent * (1.0 + esc2_pct / 100.0))}"
            if not t2_hecho
            else f"Corredor 30% libre (venta si retrocede -{trail_pct_activo:.2f}% desde pico)"
        )
    )
    plan_txt = (
        f"[{fase_tramo}] {sig_objetivo} | Stop -{trail_pct_activo:.2f}% pico: {formatear_precio(stop_efectivo_p)} "
        f"(Actual vs pico: {retroceso_pico_pct:.2f}%) | {ind_5m['lectura_tecnica']}"
    )
    return {
        "accion": "MANTENER",
        "precio_stop_dinamico": stop_efectivo_p,
        "retroceso_actual_pico_pct": retroceso_pico_pct,
        "fase_tramo": fase_tramo,
        "plan_salida_txt": plan_txt,
    }


def cargar_respaldo_excel_maestro(ejecutar_reset: bool) -> tuple[list, set]:
    candidatas_excel = []
    monedas_vetadas_perdida = set()

    if ejecutar_reset:
        return candidatas_excel, monedas_vetadas_perdida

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
                    if pnl_usd < -25.0:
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

    return candidatas_excel, monedas_vetadas_perdida


def obtener_ganadoras_mercado(precios_vivo: dict, vetadas: set, top_n: int = 8) -> list:
    candidatas = [
        m for m in precios_vivo.values()
        if m["ticker"] not in vetadas
        and float(m.get("vol_usdt", 0.0)) >= 500_000.0
        and 0.5 <= float(m.get("cambio_24h", 0.0)) <= 12.0
    ]
    candidatas.sort(key=lambda x: (-float(x.get("cambio_24h", 0.0)), -float(x.get("vol_usdt", 0.0))))
    return candidatas[:top_n]


def inicializar_estado_aprendizaje(aprendizaje_previo: dict, ejecutar_reset: bool) -> dict:
    ahora_dt = ahora_art()
    semana_iso = ahora_dt.strftime("%Y-W%V")
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    prev = {} if ejecutar_reset else dict(aprendizaje_previo or {})

    posiciones_activas = dict(prev.get("posiciones_activas_sprint") or {})
    cierres_sprint = list(prev.get("cierres_sprint") or [])
    pnl_cerrado = round(float(prev.get("pnl_cerrado_sprint_usd", 0.0)), 2)

    if pnl_cerrado == 0.0 and SALDO_RECUPERADO_MANUAL_USD != 0.0:
        pnl_cerrado = round(float(SALDO_RECUPERADO_MANUAL_USD), 2)

    obs_post_cierre = list(prev.get("monedas_en_observacion_post_cierre") or [])
    deuda_trader = dict(prev.get("deuda_recuperacion_trader") or {"TRADER_ROJO_1": 0.0, "TRADER_ROJO_2": 0.0, "TRADER_ROJO_3": 0.0})
    atribucion_conteo = dict(prev.get("conteo_atribucion_errores") or {"PASE_ASISTENTE_JEFE": 0, "TRADER_EJECUCION": 0})
    historial_mejoras = list(prev.get("historial_mejoras_sistema") or [])

    estado = {
        "version_activa": VERSION_CODIGO,
        "semana_activa": semana_iso,
        "reinicio_limpio_aplicado": bool(ejecutar_reset),
        "ts_reinicio_limpio_art": str(prev.get("ts_reinicio_limpio_art") or ts_art),
        "modo_continuo_vivo": MODO_CONTINUO_VIVO,
        "operacion_continua_sin_parar_en_meta": True,
        "poll_vivo_segundos": SEGUNDOS_POLL_VIVO,
        "intervalo_reporte_min": INTERVALO_REPORTE_MIN,
        "intervalo_excel_min": INTERVALO_EXCEL_MIN,
        "solo_lista_revisada_matriz": SOLO_LISTA_REVISADA_MATRIZ,
        "max_monedas_mesa_roja": MAX_MONEDAS_MESA_ROJA,
        "rsi_5m_minimo_impulso": RSI_5M_MINIMO_IMPULSO,
        "tope_maximo_corte_perdida_pct": TOPE_MAXIMO_CORTE_PERDIDA_PCT,
        "stop_perdida_auto_pct": STOP_PERDIDA_AUTO_PCT,
        "blindaje_piso_real_pct": BLINDAJE_PISO_REAL_PCT,
        "max_retroceso_pico_pct": MAX_RETROCESO_PICO_PCT,
        "trades_cerrados": len(cierres_sprint),
        "ganadoras": len([c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) >= 0]),
        "perdedoras": len([c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) < 0]),
        "pnl_cerrado_sprint_usd": pnl_cerrado,
        "pnl_sprint_actual_usd": pnl_cerrado,
        "deuda_recuperacion_trader": deuda_trader,
        "conteo_atribucion_errores": atribucion_conteo,
        "historial_mejoras_sistema": historial_mejoras,
        "aprendizaje_pase_asistente_jefe": dict(prev.get("aprendizaje_pase_asistente_jefe") or {}),
        "aprendizaje_por_moneda": dict(prev.get("aprendizaje_por_moneda") or {}),
        "bitacora_perdidas_y_acciones": list(prev.get("bitacora_perdidas_y_acciones") or []),
        "posiciones_activas_sprint": posiciones_activas,
        "cierres_sprint": cierres_sprint,
        "monedas_en_observacion_post_cierre": obs_post_cierre,
        "registro_perdidas_sprint": [c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) < 0],
        "operaciones_aprendizaje": dict(prev.get("operaciones_aprendizaje") or {}),
        "observaciones_ciclo": list(prev.get("observaciones_ciclo") or []),
        "stats_por_moneda": dict(prev.get("stats_por_moneda") or {}),
        "diagnostico_ia_salidas": dict(prev.get("diagnostico_ia_salidas") or {}),
        "sugerencias_mejora": list(prev.get("sugerencias_mejora") or []),
    }
    registrar_mejora_en_historial(estado, ts_art)
    return estado


def rotar_posiciones_abiertas_en_perdida(aprendizaje: dict, precios_vivo: dict) -> list[str]:
    """Al iniciar, libera solo posiciones abiertas que estén en pérdida para rotarlas a candidatas listas, conservando ganancias."""
    if not ROTAR_POSICIONES_EN_PERDIDA_AL_INICIAR or not precios_vivo:
        return []
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    semana_iso = ahora_dt.strftime("%Y-W%V")
    posiciones = dict(aprendizaje.get("posiciones_activas_sprint") or {})
    cierres = list(aprendizaje.get("cierres_sprint") or [])
    deuda_trader = dict(aprendizaje.get("deuda_recuperacion_trader") or {})
    pnl_cerrado = round(float(aprendizaje.get("pnl_cerrado_sprint_usd", 0.0)), 2)
    eventos = []

    for r_nombre in ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]:
        pos = posiciones.get(r_nombre)
        if not isinstance(pos, dict) or not pos.get("ticker"):
            continue
        tk = str(pos["ticker"])
        p_ent = float(pos.get("precio_entrada", 0.0))
        vivo = precios_vivo.get(tk, {})
        p_act = float(vivo.get("precio") or pos.get("precio_actual") or p_ent)
        if p_ent <= 0 or p_act >= p_ent:
            continue

        cap_rest = float(pos.get("capital_restante_usd") or pos.get("capital_usd") or round(CAPITAL_BASE_USD / 3.0, 2))
        var_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2)
        pnl_c = round(cap_rest * ((p_act - p_ent) / p_ent), 2)
        pnl_cerrado = round(pnl_cerrado + pnl_c, 2)
        deuda_nueva = round(float(deuda_trader.get(r_nombre, 0.0)) + max(0.0, -pnl_c), 2)
        deuda_trader[r_nombre] = deuda_nueva

        cierres.append({
            "id_operacion": f"{r_nombre}_{tk}_ROT_INICIO_{ahora_dt.strftime('%Y%m%d%H%M%S')}",
            "semana": semana_iso,
            "abierta_en": pos.get("abierta_en", ts_art),
            "cerrada_en": ts_art,
            "trader": r_nombre,
            "moneda": tk,
            "tipo_salida": "ROTACION_LIMPIA_INICIO",
            "capital_operado_usd": cap_rest,
            "precio_entrada": p_ent,
            "precio_maximo_subida": float(pos.get("precio_maximo", p_ent)),
            "max_subida_pct": float(pos.get("max_subida_pct", 0.0)),
            "precio_salida": p_act,
            "rend_cobrado_pct": var_pct,
            "pnl_usd": pnl_c,
            "ticks_duracion": int(pos.get("ticks_vivo", 1)),
            "atribucion": "ROTACION_INICIO_SESION",
            "motivo": f"Rotación limpia al iniciar por estar en pérdida ({var_pct:+.2f}% / {pnl_c:+.2f} USD), conservando ganancias acumuladas.",
            "rotada_a": f"Siguiente candidata lista del Asistente/Jefe (recuperando +{deuda_nueva:.2f} USD)",
        })
        posiciones.pop(r_nombre, None)
        eventos.append(
            f"🔄 <b>{r_nombre}</b> cerró <b>{tk}</b> en pérdida ({var_pct:+.2f}% / <b>{pnl_c:+.2f} USD</b>) y rotó de inmediato a la siguiente candidata lista (saldo cobrado: <b>{pnl_cerrado:+.2f} USD</b>)."
        )

    aprendizaje["posiciones_activas_sprint"] = posiciones
    aprendizaje["cierres_sprint"] = cierres
    aprendizaje["deuda_recuperacion_trader"] = deuda_trader
    aprendizaje["pnl_cerrado_sprint_usd"] = pnl_cerrado
    aprendizaje["pnl_sprint_actual_usd"] = pnl_cerrado
    return eventos


def _actualizar_observacion_post_cierre(obs_list: list, precios_vivo: dict, ahora_dt: datetime) -> list:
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

        if max_subida_post_pct >= 2.0 and var_actual_post_pct > 0.8:
            tendencia = "SIGUIO_SUBIENDO"
            veredicto_ia = f"REBOTE_POSTERIOR (+{max_subida_post_pct:.2f}% tras corte -{STOP_PERDIDA_AUTO_PCT:.2f}%)"
        elif max_bajada_post_pct <= -0.8 and var_actual_post_pct < 0:
            tendencia = "SIGUIO_CAYENDO"
            veredicto_ia = f"CORTE_OPTIMO_EVITO_CAIDA ({max_bajada_post_pct:.2f}% extra)"
        elif var_actual_post_pct > 0.2:
            tendencia = "LEVE_ALZA"
            veredicto_ia = f"SALIDA_BUENA (varió solo {var_actual_post_pct:+.2f}% más)"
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


def _puntaje_pre_explosion(var_24h: float, vol_usdt: float, base_score: float = 75.0, en_pre_gatillo: bool = False) -> float:
    if var_24h <= TECHO_CAMBIO_24H_ENTRADA_PCT:
        bonus_temprano = max(-2.0, min(10.0, (var_24h + 1.5) * 1.4))
    else:
        bonus_temprano = -max(6.0, (var_24h - TECHO_CAMBIO_24H_ENTRADA_PCT) * 1.5)
    bonus_liquidez = 4.0 if vol_usdt >= 2_000_000 else (2.0 if vol_usdt >= 500_000 else 0.0)
    bonus_gatillo = 12.0 if en_pre_gatillo else 0.0
    return round(base_score + bonus_temprano + bonus_liquidez + bonus_gatillo, 2)


def ejecutar_ciclo_en_vivo(
    cerebro: dict,
    estado_mc: dict,
    pool_verde_json: dict,
    candidatas_excel: list,
    rojas_auditoria_xlsx: list,
    monedas_vetadas: set,
    precios_vivo: dict,
    aprendizaje: dict,
) -> tuple[dict, list]:
    ahora_dt = ahora_art()
    ahora_epoch = ahora_dt.timestamp()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    semana_iso = ahora_dt.strftime("%Y-W%V")

    pnl_cerrado_sprint = round(float(aprendizaje.get("pnl_cerrado_sprint_usd", 0.0)), 2)
    posiciones_activas = dict(aprendizaje.get("posiciones_activas_sprint") or {})
    cierres_sprint = list(aprendizaje.get("cierres_sprint") or [])
    obs_post_cierre = list(aprendizaje.get("monedas_en_observacion_post_cierre") or [])
    deuda_por_trader = dict(aprendizaje.get("deuda_recuperacion_trader") or {})
    conteo_atrib = dict(aprendizaje.get("conteo_atribucion_errores") or {"PASE_ASISTENTE_JEFE": 0, "TRADER_EJECUCION": 0})
    perfiles_pase = dict(aprendizaje.get("aprendizaje_pase_asistente_jefe") or {})
    perfiles_moneda = dict(aprendizaje.get("aprendizaje_por_moneda") or {})
    eventos_instantaneos = []

    obs_post_cierre = _actualizar_observacion_post_cierre(obs_post_cierre, precios_vivo, ahora_dt)

    monedas_en_cooldown = set()
    for o in obs_post_cierre:
        cierre_ep = float(o.get("cierre_epoch") or 0.0)
        if cierre_ep > 0 and ((ahora_epoch - cierre_ep) / 60.0) < COOLDOWN_REENTRADA_MIN:
            monedas_en_cooldown.add(str(o.get("moneda") or ""))

    monedas_bloqueadas_por_error = {
        tk for tk, mp in perfiles_moneda.items()
        if int(mp.get("cortes_contra", 0)) >= MAX_CORTES_ANTES_BLOQUEO_SPRINT
    } | set(monedas_vetadas)

    capital_activo = CAPITAL_BASE_USD + max(0.0, pnl_cerrado_sprint) if REINVERTIR_GANANCIA_SEMANAL else CAPITAL_BASE_USD
    slot_usd = round(capital_activo / 3.0, 2)

    ordenes_ejecutables_mc = list(estado_mc.get("ordenes_ejecutables") or [])
    ordenes_rojas_mc = [
        o for o in ordenes_ejecutables_mc
        if str(o.get("carril") or "").upper() == "TRADER_ROJO_PREGATILLO"
        and "AMARILLO" not in str(o.get("color") or "").upper()
        and "VERDE" not in str(o.get("color") or "").upper()
        and not bool(o.get("en_custodia", False))
    ]
    ordenes_rojas_mc.sort(
        key=lambda x: (
            int(a_float(x.get("rank"), 99)),
            -float(a_float(x.get("score_final"), 0.0)),
        )
    )
    ordenes_verdes_mc = [
        o for o in ordenes_ejecutables_mc
        if str(o.get("carril") or "").upper() == "TRADER_VERDE_DIAS"
    ]

    e1_top10 = cerebro.get("etapa_1_cazador_top10") or []
    e2_bloque = cerebro.get("etapa_2_preexplosion") or {}
    pool_verde_mc = e2_bloque.get("pool_verde_continuo") or []
    if not pool_verde_mc and isinstance(pool_verde_json.get("monedas"), dict):
        pool_verde_mc = list(pool_verde_json["monedas"].values())
    e3_verdes_mc = cerebro.get("etapa_3_mesa_trader_verdes") or []
    e4_bloque = cerebro.get("etapa_4_mesa_trader_rojas") or {}
    e4_top10_mc = [
        r for r in (e4_bloque.get("top_10_priorizadas") or [])
        if "AMARILLO" not in str(r.get("color") or "").upper()
        and "VERDE" not in str(r.get("color") or "").upper()
    ]

    vetadas_verdes = set(monedas_vetadas)
    ganadoras_mercado = obtener_ganadoras_mercado(precios_vivo, vetadas_verdes, top_n=8)

    meta_por_tk = {}
    for p in pool_verde_mc:
        tk = normalizar_ticker(p.get("ticker"))
        if tk and tk not in vetadas_verdes:
            meta_por_tk[tk] = p
    for v in e3_verdes_mc:
        tk = normalizar_ticker(v.get("ticker"))
        if tk and tk not in vetadas_verdes:
            meta_por_tk[tk] = {**meta_por_tk.get(tk, {}), **v}

    radar_10_verdes = []
    vistos_10 = set()

    for idx, ov in enumerate(ordenes_verdes_mc, 1):
        tk = normalizar_ticker(ov.get("ticker"))
        if not tk or tk in vistos_10 or tk in vetadas_verdes:
            continue
        vistos_10.add(tk)
        vivo = precios_vivo.get(tk, {})
        horiz = str(ov.get("horizonte") or "2-5 días")
        dias_est = extraer_dias_ventana(horiz)
        p_ref = float(vivo.get("precio") or ov.get("precio_entrada") or 0.0)
        var_24h = float(vivo.get("cambio_24h", 0.0))
        vol_usdt = float(vivo.get("vol_usdt", 0.0))
        blindaje = float(ov.get("blindaje_e1", 85.0))
        tp1_v = float(ov.get("tp1") or (p_ref * (1.0 + TP1_VERDES_PCT / 100.0)))
        tp2_v = float(ov.get("tp2") or (p_ref * (1.0 + TP2_VERDES_PCT / 100.0)))
        radar_10_verdes.append({
            "rank_cazador": idx,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "RESPALDO_VERDE_MATRIZ" if p_ref > 0 else "SIN_PRECIO",
            "aprobada_jefe": dias_est <= MAX_DIAS_MADURACION_VERDE and p_ref > 0,
            "horizonte": horiz,
            "dias_maduracion_est": dias_est,
            "dentro_7_dias": dias_est <= MAX_DIAS_MADURACION_VERDE,
            "precio_actual": p_ref,
            "stop_loss": round(p_ref * (1.0 + PISO_MINIMO_GANANCIA_NETA_PCT / 100.0), 8) if p_ref > 0 else 0.0,
            "tp1": round(tp1_v, 8) if p_ref > 0 else 0.0,
            "tp2": round(tp2_v, 8) if p_ref > 0 else 0.0,
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "blindaje": blindaje,
            "impulso_score": _puntaje_pre_explosion(var_24h, vol_usdt, blindaje, en_pre_gatillo=True),
        })

    for idx, item_e1 in enumerate(e1_top10, len(radar_10_verdes) + 1):
        if len(radar_10_verdes) >= 10:
            break
        tk = normalizar_ticker(item_e1.get("ticker"))
        if not tk or tk in vistos_10 or tk in vetadas_verdes:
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
            "impulso_score": _puntaje_pre_explosion(var_24h, vol_usdt, blindaje, en_pre_gatillo=False),
        })

    for g in ganadoras_mercado:
        if len(radar_10_verdes) >= 10:
            break
        tk = normalizar_ticker(g.get("ticker"))
        if not tk or tk in vistos_10 or tk in vetadas_verdes:
            continue
        vistos_10.add(tk)
        p_ref = float(g.get("precio", 0.0))
        var_24h = float(g.get("cambio_24h", 0.0))
        vol_usdt = float(g.get("vol_usdt", 0.0))
        radar_10_verdes.append({
            "rank_cazador": len(radar_10_verdes) + 1,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "RESPALDO_VERDE_ACTIVO" if p_ref > 0 else "SIN_PRECIO",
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
            "impulso_score": _puntaje_pre_explosion(var_24h, vol_usdt, 76.0, en_pre_gatillo=False),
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
                "plan_salida": f"Salidas escalonadas + corte -{MAX_RETROCESO_PICO_PCT:.2f}% pico -> TP1 {formatear_precio(mon['tp1'])}",
                "asignacion_usd": slot_usd,
            })

    candidatas_rojas = []
    candidatas_tardias_respaldo = []
    vistos_r = set()

    def _agregar_filtrada(
        tk_raw,
        p_gatillo_raw,
        score_raw,
        fase_raw,
        alin_raw,
        bb_raw,
        var_24h_raw,
        vol_raw,
        origen_txt,
        prioridad_fuente: int,
        rank_orden: int = 99,
        tp1_orden: float = 0.0,
        tp2_orden: float = 0.0,
        prioridad_txt: str = "",
        ignorar_cooldown: bool = False,
    ):
        if len(vistos_r) >= MAX_MONEDAS_MESA_ROJA:
            return
        fase_up = str(fase_raw or "ROJO").upper()
        if "AMARILLO" in fase_up or "VERDE" in fase_up:
            return
        tk = normalizar_ticker(tk_raw)
        if not tk or tk in vistos_r or tk in tickers_asignados_verdes:
            return
        if tk in monedas_bloqueadas_por_error:
            return
        if (not ignorar_cooldown) and (tk in monedas_en_cooldown):
            return
        vivo = precios_vivo.get(tk)
        if not vivo:
            return
        p_vivo = float(vivo.get("precio") or 0.0)
        if p_vivo <= 0:
            return

        vol_usdt = float(vivo.get("vol_usdt", vol_raw if vol_raw is not None else 0.0))
        if vol_usdt < VOLUMEN_MINIMO_USDT_24H:
            return

        var_24h = float(vivo.get("cambio_24h", var_24h_raw if var_24h_raw is not None else 0.0))
        if var_24h >= 12.0 or var_24h > TECHO_CAMBIO_24H_ENTRADA_PCT:
            return

        vistos_r.add(tk)
        p_gatillo = float(p_gatillo_raw or p_vivo)
        score = float(score_raw if score_raw is not None else 78.0)
        alin = str(alin_raw or "3/4")
        spread_pct = float(vivo.get("spread_pct", 0.0))

        dist_pct = round(((p_vivo - p_gatillo) / p_gatillo) * 100.0, 2) if p_gatillo > 0 else 0.0
        en_pre_gatillo = abs(dist_pct) <= MAX_DIST_PRE_GATILLO_PCT
        es_entrada_temprana = (PISO_CAMBIO_24H_ENTRADA_PCT <= var_24h <= TECHO_CAMBIO_24H_ENTRADA_PCT)

        criterio_base = f"{origen_txt}{' [' + prioridad_txt + ']' if prioridad_txt else ''} (#{rank_orden} • Sc {score:.1f} • 24h {var_24h:+.2f}%)"
        ctx_pase = _clave_contexto_pase({
            "criterio_decision": criterio_base,
            "var_24h_entrada": var_24h,
        })
        ajuste_aprendido = float((perfiles_pase.get(ctx_pase) or {}).get("ajuste_score_pase", 0.0) or 0.0)
        penal_moneda = float((perfiles_moneda.get(tk) or {}).get("penalizacion_score", 0.0) or 0.0)

        bonus_p1 = 8.0 if "GATILLO INMEDIATO" in str(prioridad_txt).upper() else 0.0
        rank_score = round(
            _puntaje_pre_explosion(var_24h, vol_usdt, score, en_pre_gatillo=en_pre_gatillo)
            + (5.0 if ("3/4" in alin or "4/4" in alin) else 0.0)
            + (prioridad_fuente * 20.0)
            + bonus_p1
            + ajuste_aprendido
            + penal_moneda
            - min(25.0, max(0.0, (rank_orden - 1) * 2.0)),
            2,
        )
        item_r = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": "ROJO",
            "score_base": score,
            "rank_score": rank_score,
            "ajuste_aprendido_pase": round(ajuste_aprendido + penal_moneda, 2),
            "rank_orden": rank_orden,
            "prioridad_fuente": prioridad_fuente,
            "alineacion_5m": alin,
            "bb_1h": str(bb_raw or "Comprimida"),
            "precio_gatillo": p_gatillo,
            "precio_entrada": p_vivo,
            "precio_actual": p_vivo,
            "spread_pct": spread_pct,
            "tp1_orden": float(tp1_orden or 0.0),
            "tp2_orden": float(tp2_orden or 0.0),
            "distancia_pre_gatillo_pct": dist_pct,
            "en_pre_gatillo": en_pre_gatillo,
            "entrada_temprana": es_entrada_temprana,
            "estado_pre_gatillo": "PRE_GATILLO_MATRIZ" if en_pre_gatillo else "SEGUIMIENTO_GATILLO",
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "criterio_decision": criterio_base,
        }
        candidatas_rojas.append(item_r)
        if not es_entrada_temprana:
            candidatas_tardias_respaldo.append(item_r)

    for idx_o, o in enumerate(ordenes_rojas_mc[:MAX_MONEDAS_MESA_ROJA], 1):
        _agregar_filtrada(
            tk_raw=o.get("ticker"),
            p_gatillo_raw=o.get("precio_entrada"),
            score_raw=o.get("score_final", 82.0),
            fase_raw=o.get("color", "ROJO"),
            alin_raw=o.get("alineacion_5m", "3/4"),
            bb_raw=o.get("bb_1h", "Comprimida"),
            var_24h_raw=o.get("var_24h", 0.0),
            vol_raw=o.get("vol_usdt", 0.0),
            origen_txt="Matriz Pre-Gatillo ROJO",
            prioridad_fuente=12,
            rank_orden=int(a_float(o.get("rank"), idx_o)),
            tp1_orden=a_float(o.get("tp1"), 0.0),
            tp2_orden=a_float(o.get("tp2"), 0.0),
            prioridad_txt=str(o.get("prioridad") or ""),
        )

    for idx_ax, ax in enumerate(rojas_auditoria_xlsx[:MAX_MONEDAS_MESA_ROJA], 1):
        if len(vistos_r) >= MAX_MONEDAS_MESA_ROJA:
            break
        _agregar_filtrada(
            tk_raw=ax.get("ticker"),
            p_gatillo_raw=ax.get("precio_entrada"),
            score_raw=ax.get("score", 78.0),
            fase_raw="ROJO",
            alin_raw="3/4",
            bb_raw="Pre-Explosión",
            var_24h_raw=ax.get("var_24h", 0.0),
            vol_raw=0.0,
            origen_txt=ax.get("detalle", "Pre-Explosión ROJO"),
            prioridad_fuente=int(ax.get("prioridad_fuente", 10)),
            rank_orden=int(ax.get("rank_orden", idx_ax)),
            tp1_orden=float(ax.get("tp1") or 0.0),
            tp2_orden=float(ax.get("tp2") or 0.0),
        )

    for idx_e4, r in enumerate(e4_top10_mc[:MAX_MONEDAS_MESA_ROJA], 1):
        if len(vistos_r) >= MAX_MONEDAS_MESA_ROJA:
            break
        _agregar_filtrada(
            tk_raw=r.get("ticker"),
            p_gatillo_raw=r.get("precio_entrada"),
            score_raw=r.get("score_final", 80.0),
            fase_raw=r.get("color", "ROJO"),
            alin_raw=r.get("alineacion_5m", "3/4"),
            bb_raw=r.get("bb_1h", "Comprimida"),
            var_24h_raw=r.get("var_24h", 0.0),
            vol_raw=r.get("vol_usdt", 0.0),
            origen_txt="Cerebro Etapa 4 ROJO",
            prioridad_fuente=8,
            rank_orden=idx_e4,
            tp1_orden=a_float(r.get("tp1"), 0.0),
            tp2_orden=a_float(r.get("tp2"), 0.0),
        )

    if len(vistos_r) < MAX_MONEDAS_MESA_ROJA:
        for idx_ax, ax in enumerate(rojas_auditoria_xlsx[:MAX_MONEDAS_MESA_ROJA], 1):
            if len(vistos_r) >= MAX_MONEDAS_MESA_ROJA:
                break
            _agregar_filtrada(
                tk_raw=ax.get("ticker"),
                p_gatillo_raw=ax.get("precio_entrada"),
                score_raw=ax.get("score", 75.0),
                fase_raw="ROJO",
                alin_raw="3/4",
                bb_raw="Pre-Explosión",
                var_24h_raw=ax.get("var_24h", 0.0),
                vol_raw=0.0,
                origen_txt="Pre-Explosión ROJO (Relevo)",
                prioridad_fuente=7,
                rank_orden=int(ax.get("rank_orden", idx_ax)),
                tp1_orden=float(ax.get("tp1") or 0.0),
                tp2_orden=float(ax.get("tp2") or 0.0),
                ignorar_cooldown=True,
            )

    if not SOLO_LISTA_REVISADA_MATRIZ:
        for idx_ex, ex in enumerate(candidatas_excel, 1):
            if len(vistos_r) >= MAX_MONEDAS_MESA_ROJA:
                break
            _agregar_filtrada(
                tk_raw=ex.get("ticker"),
                p_gatillo_raw=ex.get("precio_entrada"),
                score_raw=ex.get("score", 78.0),
                fase_raw="ROJO",
                alin_raw="3/4",
                bb_raw="Respaldo",
                var_24h_raw=0.0,
                vol_raw=0.0,
                origen_txt=ex.get("origen", "Respaldo Maestro"),
                prioridad_fuente=5,
                rank_orden=idx_ex,
            )

    candidatas_tempranas = [c for c in candidatas_rojas if c["entrada_temprana"]]
    candidatas_tardias_respaldo.sort(key=lambda x: (-int(x["prioridad_fuente"]), int(x["rank_orden"]), -float(x["rank_score"])))
    candidatas_tempranas.sort(key=lambda x: (-int(x["prioridad_fuente"]), int(x["rank_orden"]), -float(x["rank_score"])))
    pool_combinado_rojas = candidatas_tempranas + candidatas_tardias_respaldo

    traders_rojos_nombres = ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]
    tickers_en_uso = {
        pos["ticker"] for pos in posiciones_activas.values()
        if isinstance(pos, dict) and pos.get("ticker")
    }

    def _tomar_siguiente_filtrada(excluir: set, solo_tempranas: bool = True, exigir_confirmacion: bool = False):
        origen = candidatas_tempranas if solo_tempranas else pool_combinado_rojas
        for c in origen:
            if c["ticker"] in excluir or c["ticker"] in monedas_bloqueadas_por_error:
                continue
            if exigir_confirmacion:
                p_c = float(c["precio_entrada"])
                ok_c, motivo_asist = verificar_entrada_confirmada(
                    c,
                    obtener_indicadores_5m(c["ticker"], p_c),
                    obtener_indicadores_1m(c["ticker"], p_c),
                )
                if not ok_c:
                    continue
                c["dictamen_asistente"] = motivo_asist
            return c
        if solo_tempranas:
            for c in candidatas_tardias_respaldo:
                if c["ticker"] in excluir or c["ticker"] in monedas_bloqueadas_por_error:
                    continue
                if exigir_confirmacion:
                    p_c = float(c["precio_entrada"])
                    ok_c, motivo_asist = verificar_entrada_confirmada(
                        c,
                        obtener_indicadores_5m(c["ticker"], p_c),
                        obtener_indicadores_1m(c["ticker"], p_c),
                    )
                    if not ok_c:
                        continue
                    c["dictamen_asistente"] = motivo_asist
                return c
        return None

    def _abrir_posicion_inmediata(r_nombre: str, cand: dict, cap_asignado: float) -> dict:
        tk_new = cand["ticker"]
        p_new = float(cand["precio_entrada"])
        tickers_en_uso.add(tk_new)
        ind_new = obtener_indicadores_5m(tk_new, p_new)
        deuda_relevo_ini = round(float(deuda_por_trader.get(r_nombre, 0.0)), 2)
        dictamen_asist = cand.get("dictamen_asistente") or f"PASE_DIRECTO_ASISTENTE_JEFE ({ind_new['lectura_tecnica']})"

        pos_nueva = {
            "trader": r_nombre,
            "ticker": tk_new,
            "symbol": f"{tk_new}USDT",
            "fase": "ROJO",
            "score": cand["score_base"],
            "rank_orden": cand.get("rank_orden", 99),
            "precio_gatillo": cand.get("precio_gatillo", p_new),
            "var_24h_entrada": cand.get("var_24h", 0.0),
            "distancia_pre_gatillo_pct": cand.get("distancia_pre_gatillo_pct", 0.0),
            "alineacion_5m": cand["alineacion_5m"],
            "bb_1h": cand["bb_1h"],
            "criterio_decision": f"{cand['criterio_decision']} | {dictamen_asist}",
            "precio_entrada": p_new,
            "precio_actual": p_new,
            "precio_maximo": p_new,
            "precio_minimo": p_new,
            "tp1_orden": float(cand.get("tp1_orden") or 0.0),
            "tp2_orden": float(cand.get("tp2_orden") or 0.0),
            "max_subida_pct": 0.0,
            "max_retroceso_pct": 0.0,
            "retroceso_pico_pct": 0.0,
            "capital_usd": cap_asignado,
            "capital_inicial_usd": cap_asignado,
            "capital_restante_usd": cap_asignado,
            "fraccion_restante": 1.0,
            "tramo_1_cobrado": False,
            "tramo_2_cobrado": False,
            "pnl_parcial_cobrado_op_usd": 0.0,
            "deuda_recuperacion_usd": deuda_relevo_ini,
            "var_vs_entrada_pct": 0.0,
            "pnl_op_actual_usd": 0.0,
            "lectura_tecnica_5m": ind_new["lectura_tecnica"],
            "ticks_vivo": 1,
            "abierta_en": ts_art,
        }
        atrib_ini = evaluar_atribucion_trade(pos_nueva, float(cand.get("var_24h", 0.0)))
        pos_nueva["culpable_probable"] = atrib_ini["culpable_probable"]
        pos_nueva["diagnostico_atribucion"] = atrib_ini["diagnostico_atribucion"]
        planes_salida_vivos[r_nombre] = evaluar_salidas_escalonadas(pos_nueva, p_new, p_new, ind_new)
        posiciones_activas[r_nombre] = pos_nueva
        return pos_nueva

    planes_salida_vivos = {}

    for r_nombre in traders_rojos_nombres:
        pos = posiciones_activas.get(r_nombre)
        if not isinstance(pos, dict) or not pos.get("ticker"):
            continue

        tk = pos["ticker"]
        p_ent = float(pos["precio_entrada"])

        if pos.get("capital_inicial_usd") is None:
            pos["capital_inicial_usd"] = float(pos.get("capital_usd") or slot_usd)
        if pos.get("capital_restante_usd") is None:
            pos["capital_restante_usd"] = float(pos["capital_inicial_usd"])
        if pos.get("fraccion_restante") is None:
            pos["fraccion_restante"] = 1.0
        if pos.get("pnl_parcial_cobrado_op_usd") is None:
            pos["pnl_parcial_cobrado_op_usd"] = 0.0
        if pos.get("deuda_recuperacion_usd") is None:
            pos["deuda_recuperacion_usd"] = round(float(deuda_por_trader.get(r_nombre, 0.0)), 2)

        cap_restante = float(pos["capital_restante_usd"])

        vivo = precios_vivo.get(tk, {})
        v24_vivo = float(vivo.get("cambio_24h", pos.get("var_24h_entrada", 0.0)))
        p_act = float(vivo.get("precio") or pos.get("precio_actual") or p_ent)
        p_max = max(float(pos.get("precio_maximo", p_ent)), p_act)
        p_min = min(float(pos.get("precio_minimo", p_ent)), p_act)

        var_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        max_subida_pct = round(((p_max - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        max_retroceso_pct = round(((p_min - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        retroceso_pico_pct = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0
        pnl_flotante_restante = round(cap_restante * (((p_act - p_ent) / p_ent) if p_ent > 0 else 0.0), 2)

        ind_5m = obtener_indicadores_5m(tk, p_act)
        eval_esc = evaluar_salidas_escalonadas(pos, p_act, p_max, ind_5m)
        planes_salida_vivos[r_nombre] = eval_esc

        pos["precio_actual"] = p_act
        pos["precio_maximo"] = p_max
        pos["precio_minimo"] = p_min
        pos["max_subida_pct"] = max_subida_pct
        pos["max_retroceso_pct"] = max_retroceso_pct
        pos["retroceso_pico_pct"] = retroceso_pico_pct
        pos["var_vs_entrada_pct"] = var_pct
        pos["pnl_op_actual_usd"] = pnl_flotante_restante
        pos["lectura_tecnica_5m"] = ind_5m["lectura_tecnica"]
        pos["ticks_vivo"] = int(pos.get("ticks_vivo", 1)) + 1

        atrib_actual = evaluar_atribucion_trade(pos, v24_vivo)
        pos["culpable_probable"] = atrib_actual["culpable_probable"]
        pos["diagnostico_atribucion"] = atrib_actual["diagnostico_atribucion"]

        accion = eval_esc["accion"]

        if accion in ("COBRO_PARCIAL_1", "COBRO_PARCIAL_2"):
            pnl_p = float(eval_esc["pnl_a_cerrar"])
            cap_p = float(eval_esc["capital_a_cerrar"])
            frac_v = float(eval_esc["fraccion_vendida"])

            pnl_cerrado_sprint = round(pnl_cerrado_sprint + pnl_p, 2)
            pos["capital_restante_usd"] = round(max(0.0, cap_restante - cap_p), 2)
            pos["fraccion_restante"] = round(max(0.0, float(pos["fraccion_restante"]) - frac_v), 2)
            pos["pnl_parcial_cobrado_op_usd"] = round(float(pos["pnl_parcial_cobrado_op_usd"]) + pnl_p, 2)
            pos["pnl_op_actual_usd"] = round(pos["capital_restante_usd"] * (((p_act - p_ent) / p_ent) if p_ent > 0 else 0.0), 2)

            deuda_actual_t = round(float(deuda_por_trader.get(r_nombre, 0.0)), 2)
            if deuda_actual_t > 0 and pnl_p > 0:
                deuda_cubierta = min(deuda_actual_t, pnl_p)
                deuda_rest = round(max(0.0, deuda_actual_t - deuda_cubierta), 2)
                deuda_por_trader[r_nombre] = deuda_rest
                pos["deuda_recuperacion_usd"] = deuda_rest

            if accion == "COBRO_PARCIAL_1":
                pos["tramo_1_cobrado"] = True
            else:
                pos["tramo_2_cobrado"] = True

            _registrar_aprendizaje_error_y_moneda(aprendizaje, pos, "PARCIAL", pnl_p, eval_esc["motivo"], ts_art, v24_vivo)
            perfiles_pase = dict(aprendizaje.get("aprendizaje_pase_asistente_jefe") or {})
            perfiles_moneda = dict(aprendizaje.get("aprendizaje_por_moneda") or {})

            id_parcial = f"{r_nombre}_{tk}_T{eval_esc['tramo_num']}_{ahora_dt.strftime('%Y%m%d%H%M%S')}"
            cierres_sprint.append({
                "id_operacion": id_parcial,
                "semana": semana_iso,
                "abierta_en": pos.get("abierta_en", ts_art),
                "cerrada_en": ts_art,
                "trader": r_nombre,
                "moneda": tk,
                "tipo_salida": f"PARCIAL_{eval_esc['tramo_num']}/3 ({eval_esc['porcentaje_tramo']}%)",
                "capital_operado_usd": cap_p,
                "precio_entrada": p_ent,
                "precio_maximo_subida": p_max,
                "max_subida_pct": max_subida_pct,
                "precio_salida": p_act,
                "rend_cobrado_pct": var_pct,
                "pnl_usd": pnl_p,
                "ticks_duracion": pos["ticks_vivo"],
                "atribucion": pos.get("culpable_probable", "EN_REGLA"),
                "motivo": eval_esc["motivo"],
                "rotada_a": f"Sigue corriendo {int(round(pos['fraccion_restante']*100))}% (trailing desde pico)",
            })

            eventos_instantaneos.append(
                f"💵 <b>{r_nombre}</b> cobró <b>PARCIAL {eval_esc['tramo_num']}/3 ({eval_esc['porcentaje_tramo']}%)</b> de <b>{tk}</b>:\n"
                f"   Entrada <code>{formatear_precio(p_ent)}</code> → Cobro <code>{formatear_precio(p_act)}</code> "
                f"(<b>+{pnl_p:.2f} USD / +{var_pct:.2f}%</b>)\n"
                f"   ↳ Sigue con el <b>{int(round(pos['fraccion_restante']*100))}%</b> restante"
            )

        elif accion == "CORTE_PERDIDA_ROTACION":
            pnl_c = float(eval_esc["pnl_a_cerrar"])
            cap_c = float(eval_esc["capital_a_cerrar"])
            pnl_cerrado_sprint = round(pnl_cerrado_sprint + pnl_c, 2)
            faltante_a_recuperar = round(max(0.0, -pnl_c), 2)

            culpable_corte = atrib_actual["culpable_probable"]
            if culpable_corte == "PASE_ASISTENTE_JEFE":
                conteo_atrib["PASE_ASISTENTE_JEFE"] = int(conteo_atrib.get("PASE_ASISTENTE_JEFE", 0)) + 1
            else:
                culpable_corte = "TRADER_EJECUCION"
                conteo_atrib["TRADER_EJECUCION"] = int(conteo_atrib.get("TRADER_EJECUCION", 0)) + 1

            m_ap = _registrar_aprendizaje_error_y_moneda(aprendizaje, pos, "CORTE", pnl_c, eval_esc["motivo"], ts_art, v24_vivo)
            perfiles_pase = dict(aprendizaje.get("aprendizaje_pase_asistente_jefe") or {})
            perfiles_moneda = dict(aprendizaje.get("aprendizaje_por_moneda") or {})
            vetada_ahora = False
            if int(m_ap.get("cortes_contra", 0)) >= MAX_CORTES_ANTES_BLOQUEO_SPRINT:
                monedas_bloqueadas_por_error.add(tk)
                vetada_ahora = True

            deuda_acum_t = round(float(deuda_por_trader.get(r_nombre, 0.0)) + faltante_a_recuperar, 2)
            deuda_por_trader[r_nombre] = deuda_acum_t

            tickers_en_uso.discard(tk)
            monedas_en_cooldown.add(tk)
            posiciones_activas.pop(r_nombre, None)

            # Busca al instante la siguiente candidata lista del Asistente y Jefe y entra sin esperar
            siguiente = _tomar_siguiente_filtrada(
                tickers_en_uso | monedas_en_cooldown,
                solo_tempranas=True,
                exigir_confirmacion=True,
            ) or _tomar_siguiente_filtrada(
                tickers_en_uso,
                solo_tempranas=False,
                exigir_confirmacion=True,
            )

            cap_relevo = round((CAPITAL_BASE_USD + max(0.0, pnl_cerrado_sprint)) / 3.0, 2) if REINVERTIR_GANANCIA_SEMANAL else round(CAPITAL_BASE_USD / 3.0, 2)
            if siguiente:
                pos_relevo = _abrir_posicion_inmediata(r_nombre, siguiente, cap_relevo)
                rotada_a = f"{pos_relevo['ticker']} @ {formatear_precio(pos_relevo['precio_entrada'])}"
            else:
                rotada_a = "BUSCANDO_CANDIDATA_LISTA_MATRIZ"

            id_corte = f"{r_nombre}_{tk}_CORTE_{ahora_dt.strftime('%Y%m%d%H%M%S')}"
            causa_det = _construir_causa_perdida(
                trader=r_nombre,
                moneda=tk,
                p_ent=p_ent,
                p_max=p_max,
                p_sal=p_act,
                var_pct=var_pct,
                pnl_usd=pnl_c,
                motivo_tecnico=eval_esc["motivo"],
                atrib=culpable_corte,
                var_24h=v24_vivo,
            )

            cierres_sprint.append({
                "id_operacion": id_corte,
                "semana": semana_iso,
                "abierta_en": pos.get("abierta_en", ts_art),
                "cerrada_en": ts_art,
                "trader": r_nombre,
                "moneda": tk,
                "tipo_salida": "CORTE_AUTO_RELEVO_INMEDIATO",
                "capital_operado_usd": cap_c,
                "precio_entrada": p_ent,
                "precio_maximo_subida": p_max,
                "max_subida_pct": max_subida_pct,
                "precio_salida": p_act,
                "rend_cobrado_pct": var_pct,
                "pnl_usd": pnl_c,
                "ticks_duracion": pos["ticks_vivo"],
                "atribucion": culpable_corte,
                "motivo": causa_det,
                "rotada_a": f"{rotada_a} (debe recuperar +{deuda_acum_t:.2f} USD)",
            })

            veto_txt = " | 🚫 <b>VETADA (2 cortes)</b>" if vetada_ahora else ""
            eventos_instantaneos.append(
                f"🛑 <b>{r_nombre}</b> cortó <b>{tk}</b> en pérdida: ent <code>{formatear_precio(p_ent)}</code> → corte <code>{formatear_precio(p_act)}</code> "
                f"({var_pct:+.2f}% / <b>{pnl_c:+.2f} USD</b>){veto_txt}\n"
                f"   ↳ Entró al instante en candidata lista: <b>{html.escape(rotada_a)}</b> (recuperando +{deuda_acum_t:.2f} USD)"
            )

        elif accion == "CIERRE_TOTAL_RESTANTE":
            pnl_f = float(eval_esc["pnl_a_cerrar"])
            cap_f = float(eval_esc["capital_a_cerrar"])
            pnl_total_op = round(float(pos["pnl_parcial_cobrado_op_usd"]) + pnl_f, 2)

            pnl_cerrado_sprint = round(pnl_cerrado_sprint + pnl_f, 2)
            deuda_actual_t = round(float(deuda_por_trader.get(r_nombre, 0.0)), 2)
            if deuda_actual_t > 0 and pnl_f > 0:
                deuda_cubierta = min(deuda_actual_t, pnl_f)
                deuda_por_trader[r_nombre] = round(max(0.0, deuda_actual_t - deuda_cubierta), 2)

            _registrar_aprendizaje_error_y_moneda(aprendizaje, pos, "CIERRE_FINAL", pnl_f, eval_esc["motivo"], ts_art, v24_vivo)
            perfiles_pase = dict(aprendizaje.get("aprendizaje_pase_asistente_jefe") or {})
            perfiles_moneda = dict(aprendizaje.get("aprendizaje_por_moneda") or {})

            tickers_en_uso.discard(tk)
            monedas_en_cooldown.add(tk)
            posiciones_activas.pop(r_nombre, None)

            siguiente = _tomar_siguiente_filtrada(
                tickers_en_uso | monedas_en_cooldown,
                solo_tempranas=True,
                exigir_confirmacion=True,
            ) or _tomar_siguiente_filtrada(
                tickers_en_uso,
                solo_tempranas=False,
                exigir_confirmacion=True,
            )

            cap_relevo = round((CAPITAL_BASE_USD + max(0.0, pnl_cerrado_sprint)) / 3.0, 2) if REINVERTIR_GANANCIA_SEMANAL else round(CAPITAL_BASE_USD / 3.0, 2)
            if siguiente:
                pos_relevo = _abrir_posicion_inmediata(r_nombre, siguiente, cap_relevo)
                rotada_a = f"{pos_relevo['ticker']} @ {formatear_precio(pos_relevo['precio_entrada'])}"
            else:
                rotada_a = "BUSCANDO_CANDIDATA_LISTA_MATRIZ"

            id_final = f"{r_nombre}_{tk}_FINAL_{ahora_dt.strftime('%Y%m%d%H%M%S')}"

            cierres_sprint.append({
                "id_operacion": id_final,
                "semana": semana_iso,
                "abierta_en": pos.get("abierta_en", ts_art),
                "cerrada_en": ts_art,
                "trader": r_nombre,
                "moneda": tk,
                "tipo_salida": f"CIERRE_FINAL ({eval_esc['porcentaje_tramo']}%)",
                "capital_operado_usd": cap_f,
                "precio_entrada": p_ent,
                "precio_maximo_subida": p_max,
                "max_subida_pct": max_subida_pct,
                "precio_salida": p_act,
                "rend_cobrado_pct": var_pct,
                "pnl_usd": pnl_f,
                "ticks_duracion": pos["ticks_vivo"],
                "atribucion": "CIERRE_POSITIVO" if pnl_f > 0 else ("BLINDAJE_BREAKEVEN" if pnl_f == 0 else "CORTE_CON_PERDIDA"),
                "motivo": eval_esc["motivo"],
                "rotada_a": rotada_a,
            })

            obs_post_cierre.append({
                "id_operacion": id_final,
                "trader": r_nombre,
                "moneda": tk,
                "cerrada_en": ts_art,
                "cierre_epoch": ahora_epoch,
                "precio_entrada_op": p_ent,
                "precio_salida": p_act,
                "rend_cobrado_pct": var_pct,
                "pnl_cobrado_usd": pnl_total_op,
                "precio_actual_post": p_act,
                "precio_maximo_post": p_act,
                "precio_minimo_post": p_act,
                "var_actual_post_pct": 0.0,
                "max_subida_post_pct": 0.0,
                "max_bajada_post_pct": 0.0,
                "tendencia_post_cierre": "RECIEN_CERRADA_EN_OBSERVACION",
                "veredicto_ia_salida": "Monitoreando comportamiento tras señal de venta...",
                "estado_observacion": "EN_OBSERVACION_ACTIVA",
                "horas_observada": 0.0,
                "ultima_revision_art": ts_art,
            })

            eventos_instantaneos.append(
                f"🏆 <b>{r_nombre}</b> vendió <b>{tk}</b> ({html.escape(eval_esc['motivo'])}):\n"
                f"   Entrada <code>{formatear_precio(p_ent)}</code> → Pico <code>{formatear_precio(p_max)}</code> (+{max_subida_pct:.2f}%) → "
                f"Salida <code>{formatear_precio(p_act)}</code> ({retroceso_pico_pct:.2f}% desde pico | Tramo: <b>{pnl_f:+.2f} USD</b> | Total Op: <b>{pnl_total_op:+.2f} USD</b>)\n"
                f"   ↳ Rotó al instante a <b>{html.escape(rotada_a)}</b> | <b>{tk}</b> pasó a 👁️ <b>Observación Post-Cierre IA</b>"
            )

    # Llenado inmediato de cualquier cupo libre entre los 3 Traders Rojos (nunca deja cupos ociosos si hay candidatas)
    cap_nuevo_slot = round((CAPITAL_BASE_USD + max(0.0, pnl_cerrado_sprint)) / 3.0, 2) if REINVERTIR_GANANCIA_SEMANAL else round(CAPITAL_BASE_USD / 3.0, 2)
    for r_nombre in traders_rojos_nombres:
        if r_nombre in posiciones_activas and posiciones_activas[r_nombre].get("ticker"):
            continue
        cand = _tomar_siguiente_filtrada(
            tickers_en_uso | monedas_en_cooldown,
            solo_tempranas=True,
            exigir_confirmacion=True,
        ) or _tomar_siguiente_filtrada(
            tickers_en_uso,
            solo_tempranas=False,
            exigir_confirmacion=True,
        )
        if not cand:
            continue
        pos_nueva = _abrir_posicion_inmediata(r_nombre, cand, cap_nuevo_slot)
        deuda_relevo_ini = round(float(deuda_por_trader.get(r_nombre, 0.0)), 2)
        rec_msg = f" [Relevo recuperando +{deuda_relevo_ini:.2f} USD]" if deuda_relevo_ini > 0 else ""
        eventos_instantaneos.append(
            f"⚡ <b>{r_nombre}</b> entró en <b>{pos_nueva['ticker']}</b> @ <code>{formatear_precio(pos_nueva['precio_entrada'])}</code>{rec_msg} ({pos_nueva['criterio_decision']})"
        )

    reservados_adelante = set(tickers_en_uso) | monedas_en_cooldown | monedas_bloqueadas_por_error
    grupo_trader_rojo = []
    top_3_rojas_out = []
    segunda_en_mira_out = []
    proximas_vistas_out = []

    def _tomar_relevo_limpio() -> dict | None:
        c_libre = _tomar_siguiente_filtrada(reservados_adelante, solo_tempranas=True, exigir_confirmacion=False)
        if c_libre:
            reservados_adelante.add(c_libre["ticker"])
            return c_libre
        for c_fb in pool_combinado_rojas:
            if (
                c_fb["ticker"] not in tickers_en_uso
                and c_fb["ticker"] not in reservados_adelante
                and c_fb["ticker"] not in monedas_bloqueadas_por_error
            ):
                reservados_adelante.add(c_fb["ticker"])
                return c_fb
        return None

    for idx_r, r_nombre in enumerate(traders_rojos_nombres):
        deuda_t = round(float(deuda_por_trader.get(r_nombre, 0.0)), 2)
        tag_rec = f" [Rec +{deuda_t:.2f}$]" if deuda_t > 0 else ""

        paso1_mon = _tomar_relevo_limpio()
        if paso1_mon:
            segunda_en_mira_out.append(paso1_mon)
            relevo_txt = f"{paso1_mon['ticker']} @ {formatear_precio(paso1_mon['precio_entrada'])}{tag_rec} (Paso +1)"
        else:
            relevo_txt = f"Vigilando Pre-Explosión / Matriz{tag_rec}"

        paso2_mon = _tomar_relevo_limpio()
        if paso2_mon:
            proximas_vistas_out.append(paso2_mon)
            proxima_vista_txt = f"{paso2_mon['ticker']} @ {formatear_precio(paso2_mon['precio_entrada'])} (Paso +2)"
        else:
            proxima_vista_txt = "Vigilando Pre-Explosión / Matriz"

        pos = posiciones_activas.get(r_nombre)
        if isinstance(pos, dict) and pos.get("ticker"):
            tk = pos["ticker"]
            p_e = float(pos["precio_entrada"])
            p_a = float(pos["precio_actual"])
            p_m = float(pos["precio_maximo"])
            max_sub_pct = float(pos.get("max_subida_pct", 0.0))
            ret_pico_pct = float(pos.get("retroceso_pico_pct", 0.0))
            cap_ini = float(pos.get("capital_inicial_usd", slot_usd))
            cap_rest = float(pos.get("capital_restante_usd", cap_ini))
            frac_rest_pct = int(round(float(pos.get("fraccion_restante", 1.0)) * 100))
            pnl_ya_cobrado_op = round(float(pos.get("pnl_parcial_cobrado_op_usd", 0.0)), 2)
            deuda_op = round(float(pos.get("deuda_recuperacion_usd", deuda_t)), 2)

            eval_s = planes_salida_vivos.get(r_nombre) or evaluar_salidas_escalonadas(
                pos, p_a, p_m, obtener_indicadores_5m(tk, p_a)
            )
            esc1_p_eff = _umbral_pct_desde_entrada(p_e, pos.get("tp1_orden", 0.0), ESCALON_1_PCT)
            esc2_p_eff = _umbral_pct_desde_entrada(p_e, pos.get("tp2_orden", 0.0), ESCALON_2_PCT)
            tp1_p = round(p_e * (1.0 + esc1_p_eff / 100.0), 8)
            tp2_p = round(p_e * (1.0 + esc2_p_eff / 100.0), 8)
            var_vs_ent_pct = float(pos.get("var_vs_entrada_pct", 0.0))
            pnl_op_actual_usd = float(pos.get("pnl_op_actual_usd", 0.0))

            if pos.get("tramo_2_cobrado"):
                estado_op = "CORREDOR_LIBRE_30%"
            elif pos.get("tramo_1_cobrado"):
                estado_op = "ESCALON_1_COBRADO (60%)"
            elif (not pos.get("tramo_1_cobrado")) and max_sub_pct >= BLINDAJE_BREAKEVEN_ACT_PCT:
                estado_op = f"BLINDADO_+{BLINDAJE_PISO_REAL_PCT:.2f}%"
            elif pnl_op_actual_usd > 0:
                estado_op = "EN_SUBIDA_100%"
            elif pnl_op_actual_usd < 0:
                estado_op = f"CORTE_MAX_-{STOP_PERDIDA_AUTO_PCT:.2f}%"
            else:
                estado_op = "OPERANDO_EN_VIVO"

            item_rojo = {
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": estado_op,
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "fase": "ROJO",
                "score": float(pos.get("score", 80.0)),
                "alineacion_5m": pos.get("alineacion_5m", "3/4"),
                "bb_1h": pos.get("bb_1h", "Comprimida"),
                "lectura_tecnica_5m": pos.get("lectura_tecnica_5m", ""),
                "criterio_decision": pos.get("criterio_decision", ""),
                "culpable_probable": pos.get("culpable_probable", "EN_REGLA"),
                "diagnostico_atribucion": pos.get("diagnostico_atribucion", ""),
                "deuda_recuperacion_usd": deuda_op,
                "precio_entrada": p_e,
                "precio_actual": p_a,
                "precio_maximo": p_m,
                "max_subida_pct": max_sub_pct,
                "retroceso_pico_pct": ret_pico_pct,
                "fraccion_restante_pct": frac_rest_pct,
                "pnl_parcial_cobrado_op_usd": pnl_ya_cobrado_op,
                "stop_loss": eval_s["precio_stop_dinamico"],
                "tp1": tp1_p,
                "tp2": tp2_p,
                "plan_salida": eval_s["plan_salida_txt"],
                "siguiente_relevo": relevo_txt,
                "segunda_en_mira": paso1_mon["ticker"] if paso1_mon else "—",
                "proxima_vista": proxima_vista_txt,
                "var_vs_entrada_pct": var_vs_ent_pct,
                "alcance_ganadora_txt": (
                    f"Vivo ({frac_rest_pct}%): {pnl_op_actual_usd:+.2f} USD | "
                    f"Pico +{max_sub_pct:.2f}% (vs pico {ret_pico_pct:.2f}%)"
                ),
                "asignacion_usd": cap_rest,
                "ganancia_op_tp1_usd": round(cap_ini * ESCALON_1_FRACCION * (esc1_p_eff / 100.0), 2),
                "ganancia_op_tp2_usd": round(cap_ini * ESCALON_2_FRACCION * (esc2_p_eff / 100.0), 2),
                "pnl_op_actual_usd": pnl_op_actual_usd,
                "var_24h": float(precios_vivo.get(tk, {}).get("cambio_24h", 0.0)),
                "ciclos_abierta": int(pos.get("ticks_vivo", 1)),
            }
            grupo_trader_rojo.append(item_rojo)
            top_3_rojas_out.append(item_rojo)
        else:
            item_espera = {
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": "BUSCANDO_CANDIDATA_LISTA_MATRIZ",
                "ticker": "—",
                "symbol": "—",
                "fase": "ROJO",
                "score": 0.0,
                "alineacion_5m": "—",
                "bb_1h": "—",
                "lectura_tecnica_5m": f"Escaneando {MAX_MONEDAS_MESA_ROJA} candidatas listas sin detener ciclo",
                "criterio_decision": "Esperando nueva candidata revisada por Asistente y Jefe",
                "culpable_probable": "EN_REGLA",
                "diagnostico_atribucion": "Listo para entrar apenas aparezca candidata en lista",
                "deuda_recuperacion_usd": deuda_t,
                "precio_entrada": 0.0,
                "precio_actual": 0.0,
                "precio_maximo": 0.0,
                "precio_minimo": 0.0,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "fraccion_restante_pct": 0,
                "pnl_parcial_cobrado_op_usd": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "plan_salida": "Sin posición abierta; listo para rotación inmediata",
                "siguiente_relevo": relevo_txt,
                "segunda_en_mira": paso1_mon["ticker"] if paso1_mon else "—",
                "proxima_vista": proxima_vista_txt,
                "var_vs_entrada_pct": 0.0,
                "alcance_ganadora_txt": "Listo para rotación inmediata",
                "asignacion_usd": cap_nuevo_slot,
                "ganancia_op_tp1_usd": 0.0,
                "ganancia_op_tp2_usd": 0.0,
                "pnl_op_actual_usd": 0.0,
                "var_24h": 0.0,
                "ciclos_abierta": 0,
            }
            grupo_trader_rojo.append(item_espera)

    pnl_vivo_rojas = round(sum(float(t.get("pnl_op_actual_usd", 0.0)) for t in grupo_trader_rojo), 2)
    pnl_neto_semana = round(pnl_cerrado_sprint + pnl_vivo_rojas, 2)
    faltante_meta = round(max(0.0, META_SEMANAL_USD - pnl_neto_semana), 2)
    deuda_total_activa = round(sum(max(0.0, float(v)) for v in deuda_por_trader.values()), 2)

    aprendizaje["version_activa"] = VERSION_CODIGO
    aprendizaje["operacion_continua_sin_parar_en_meta"] = True
    aprendizaje["pnl_cerrado_sprint_usd"] = pnl_cerrado_sprint
    aprendizaje["pnl_sprint_actual_usd"] = pnl_neto_semana
    aprendizaje["deuda_recuperacion_trader"] = deuda_por_trader
    aprendizaje["conteo_atribucion_errores"] = conteo_atrib
    aprendizaje["posiciones_activas_sprint"] = posiciones_activas
    aprendizaje["cierres_sprint"] = cierres_sprint[-300:]
    aprendizaje["monedas_en_observacion_post_cierre"] = obs_post_cierre[-120:]
    aprendizaje["trades_cerrados"] = len(cierres_sprint)
    aprendizaje["ganadoras"] = len([c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) >= 0])
    aprendizaje["perdedoras"] = len([c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) < 0])
    aprendizaje["registro_perdidas_sprint"] = [c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) < 0]

    calculadora = {
        "capital_base_usd": round(capital_activo, 2),
        "capital_por_trader_usd": round(capital_activo / 3.0, 2),
        "meta_semanal_usd": round(META_SEMANAL_USD, 2),
        "dias_sprint": DIAS_SPRINT_META,
        "ritmo_diario_usd": round(faltante_meta / max(1, DIAS_SPRINT_META), 2),
        "pnl_cerrado_sprint_usd": pnl_cerrado_sprint,
        "pnl_vivo_simulado_usd": pnl_vivo_rojas,
        "pnl_sprint_actual_usd": pnl_neto_semana,
        "deuda_recuperacion_activa_usd": deuda_total_activa,
        "faltante_para_meta_usd": faltante_meta,
        "meta_alcanzada": pnl_neto_semana >= META_SEMANAL_USD,
        "sigue_operando_tras_meta": True,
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

    mesa_rojas_completa = list(pool_combinado_rojas[:MAX_MONEDAS_MESA_ROJA])
    vistos_mesa_10 = {m["ticker"] for m in mesa_rojas_completa}
    if len(mesa_rojas_completa) < MAX_MONEDAS_MESA_ROJA:
        for ax in rojas_auditoria_xlsx:
            if len(mesa_rojas_completa) >= MAX_MONEDAS_MESA_ROJA:
                break
            tk_ax = normalizar_ticker(ax.get("ticker"))
            if (
                not tk_ax
                or tk_ax in vistos_mesa_10
                or tk_ax in tickers_asignados_verdes
                or tk_ax in monedas_bloqueadas_por_error
            ):
                continue
            vivo_ax = precios_vivo.get(tk_ax, {})
            p_ax = float(vivo_ax.get("precio") or ax.get("precio_entrada") or 0.0)
            v24_ax = float(vivo_ax.get("cambio_24h", ax.get("var_24h", 0.0)))
            if p_ax > 0 and v24_ax < 12.0:
                vistos_mesa_10.add(tk_ax)
                mesa_rojas_completa.append({
                    "ticker": tk_ax,
                    "score_base": float(ax.get("score", 75.0)),
                    "alineacion_5m": "3/4",
                    "estado_pre_gatillo": "MESA_ROJO_COMPLETA",
                    "criterio_decision": ax.get("detalle", "Pre-Explosión ROJO"),
                    "precio_entrada": p_ax,
                    "var_24h": v24_ax,
                })

    mesa_limpia_rojas = [
        {
            "rank": i + 1,
            "ticker": c["ticker"],
            "fase": "ROJO",
            "score": c["score_base"],
            "alineacion_5m": c["alineacion_5m"],
            "aprobada_jefe": True,
            "motivo_jefe": f"[{c['estado_pre_gatillo']}] {c['criterio_decision']}",
            "precio_ref": c["precio_entrada"],
            "var_24h": c["var_24h"],
        }
        for i, c in enumerate(mesa_rojas_completa[:MAX_MONEDAS_MESA_ROJA])
    ]

    salida = {
        "bot": "TRADER IA AUTÓNOMO BETA",
        "mercado": "BINANCE_SPOT",
        "version": VERSION_CODIGO,
        "descripcion_mejora_actual": DESCRIPCION_MEJORA_V67,
        "actualizado_art": ts_art,
        "semana": semana_iso,
        "operacion_continua_sin_parar_en_meta": True,
        "poll_vivo_segundos": SEGUNDOS_POLL_VIVO,
        "intervalo_reporte_min": INTERVALO_REPORTE_MIN,
        "intervalo_excel_min": INTERVALO_EXCEL_MIN,
        "stop_perdida_auto_pct": STOP_PERDIDA_AUTO_PCT,
        "blindaje_piso_real_pct": BLINDAJE_PISO_REAL_PCT,
        "max_retroceso_pico_pct": MAX_RETROCESO_PICO_PCT,
        "techo_cambio_24h_entrada_pct": TECHO_CAMBIO_24H_ENTRADA_PCT,
        "monedas_ganadoras_vivo": ganadoras_mercado,
        "vineta_1_grupo_trader_verde": {
            "traders_count": 3,
            "radar_10_cazador_tactico": radar_10_verdes,
            "traders": grupo_trader_verde,
        },
        "vineta_2_grupo_trader_rojo": {
            "traders_count": 3,
            "stop_perdida_auto_pct": STOP_PERDIDA_AUTO_PCT,
            "deuda_recuperacion_activa_usd": deuda_total_activa,
            "top_3_rojas": top_3_rojas_out,
            "segunda_en_mira_rojas": segunda_en_mira_out,
            "proximas_vistas_rojas": proximas_vistas_out,
            "traders": grupo_trader_rojo,
            "registro_perdidas_rojas": aprendizaje["registro_perdidas_sprint"],
            "bitacora_perdidas_y_acciones": aprendizaje.get("bitacora_perdidas_y_acciones", []),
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
            "rol_trader": f"Sincronizado V6.7 + Entrada directa lista Asistente/Jefe Top {MAX_MONEDAS_MESA_ROJA} + Corte -{STOP_PERDIDA_AUTO_PCT:.2f}% con relevo inmediato + Operación continua sin parar tras meta + Blindaje +{BLINDAJE_PISO_REAL_PCT:.2f}% + 40/30/30",
            "operaciones_rojas": [
                {
                    "trader": t["trader"],
                    "moneda": t["ticker"],
                    "pase_asistentes_jefe": t["criterio_decision"],
                    "atribucion": f"{t.get('culpable_probable', 'EN_REGLA')} ({t.get('diagnostico_atribucion', '')})",
                    "deuda_recuperacion_usd": t.get("deuda_recuperacion_usd", 0.0),
                    "entrada_pre_gatillo": t["precio_entrada"],
                    "precio_maximo_subida": t["precio_maximo"],
                    "max_subida_pct": t["max_subida_pct"],
                    "retroceso_pico_pct": t["retroceso_pico_pct"],
                    "fraccion_restante_pct": t["fraccion_restante_pct"],
                    "pnl_parcial_cobrado_op_usd": t["pnl_parcial_cobrado_op_usd"],
                    "precio_actual": t["precio_actual"],
                    "lectura_tecnica_5m": t.get("lectura_tecnica_5m", ""),
                    "plan_salida": t["plan_salida"],
                    "siguiente_relevo": t["siguiente_relevo"],
                    "segunda_en_mira": t.get("segunda_en_mira", "—"),
                    "proxima_vista": t.get("proxima_vista", "—"),
                    "estado_seguimiento": t["estado"],
                    "alcance_ganadora": t["alcance_ganadora_txt"],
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
            "historial_mejoras_sistema": aprendizaje.get("historial_mejoras_sistema", []),
            "total_perdidas_registradas": len(aprendizaje["registro_perdidas_sprint"]),
            "registro_perdidas": aprendizaje["registro_perdidas_sprint"],
            "bitacora_perdidas_y_acciones": aprendizaje.get("bitacora_perdidas_y_acciones", []),
        },
    }

    return salida, eventos_instantaneos


def registrar_aprendizaje_tick(aprendizaje: dict, salida: dict, registrar_obs: bool = False) -> dict:
    ahora_dt = ahora_art()
    ts_art = salida.get("actualizado_art") or ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")

    operaciones_ai = dict(aprendizaje.get("operaciones_aprendizaje") or {})
    observaciones = list(aprendizaje.get("observaciones_ciclo") or [])
    stats_monedas = dict(aprendizaje.get("stats_por_moneda") or {})
    obs_post = list(aprendizaje.get("monedas_en_observacion_post_cierre") or [])
    conteo_atrib = dict(aprendizaje.get("conteo_atribucion_errores") or {"PASE_ASISTENTE_JEFE": 0, "TRADER_EJECUCION": 0})
    deuda_trader = dict(aprendizaje.get("deuda_recuperacion_trader") or {})
    perfiles_pase = dict(aprendizaje.get("aprendizaje_pase_asistente_jefe") or {})
    perfiles_moneda = dict(aprendizaje.get("aprendizaje_por_moneda") or {})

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
            "retroceso_pico_pct": float(t.get("retroceso_pico_pct", 0.0)),
            "fraccion_restante_pct": t.get("fraccion_restante_pct", 100),
            "pnl_parcial_cobrado_usd": t.get("pnl_parcial_cobrado_op_usd", 0.0),
            "deuda_recuperacion_usd": t.get("deuda_recuperacion_usd", 0.0),
            "atribucion": t.get("culpable_probable", "EN_REGLA"),
            "diagnostico_atribucion": t.get("diagnostico_atribucion", ""),
            "precio_actual": float(t.get("precio_actual", 0.0)),
            "lectura_tecnica_5m": t.get("lectura_tecnica_5m", ""),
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
                "atribucion": t.get("culpable_probable", "EN_REGLA"),
                "entrada": float(t.get("precio_entrada", 0.0)),
                "max_subida_pct": float(t.get("max_subida_pct", 0.0)),
                "retroceso_pico_pct": float(t.get("retroceso_pico_pct", 0.0)),
                "var_vs_entrada_pct": float(t.get("var_vs_entrada_pct", 0.0)),
                "pnl_usd": pnl_op,
                "relevo": t.get("siguiente_relevo", ""),
            })

    salidas_optimas = [o for o in obs_post if "OPTIMO" in str(o.get("veredicto_ia_salida", "")) or "ACERTADA" in str(o.get("veredicto_ia_salida", ""))]
    rebotes_post = [o for o in obs_post if "REBOTE" in str(o.get("veredicto_ia_salida", ""))]
    prom_subida_post = round(sum(float(o.get("max_subida_post_pct", 0.0)) for o in obs_post) / len(obs_post), 2) if obs_post else 0.0
    prom_bajada_post = round(sum(float(o.get("max_bajada_post_pct", 0.0)) for o in obs_post) / len(obs_post), 2) if obs_post else 0.0

    fallos_pase = int(conteo_atrib.get("PASE_ASISTENTE_JEFE", 0))
    fallos_trader = int(conteo_atrib.get("TRADER_EJECUCION", 0))
    deuda_activa = round(sum(max(0.0, float(v)) for v in deuda_trader.values()), 2)

    sugerencias = []
    monedas_con_cortes = sorted(
        [m for m in perfiles_moneda.values() if int(m.get("cortes_contra", 0)) > 0],
        key=lambda x: (-int(x.get("cortes_contra", 0)), float(x.get("penalizacion_score", 0.0))),
    )
    peores_pases = sorted(
        perfiles_pase.values(),
        key=lambda x: (-int(x.get("cortes_contra", 0)), float(x.get("ajuste_score_pase", 0.0))),
    )

    if monedas_con_cortes:
        mc0 = monedas_con_cortes[0]
        sugerencias.append(
            f"Aprendizaje por moneda ({mc0.get('moneda')}, {mc0.get('cortes_contra')} corte(s), penalización {mc0.get('penalizacion_score', 0.0):.1f} pts): {mc0.get('regla_aprendida')}"
        )
    if peores_pases and int(peores_pases[0].get("cortes_contra", 0)) > 0:
        sugerencias.append(
            f"Aprendizaje Asistente/Jefe en '{peores_pases[0].get('contexto')}': {peores_pases[0].get('ultima_leccion')}"
        )
    elif fallos_pase > fallos_trader and fallos_pase > 0:
        sugerencias.append(
            f"Auditoría IA: predominan desvíos en Pase Asistente/Jefe ({fallos_pase} vs {fallos_trader} en Trader)."
        )
    elif fallos_trader > 0:
        sugerencias.append(
            f"Auditoría IA: {fallos_trader} cortes en Trader con tope -{STOP_PERDIDA_AUTO_PCT:.2f}% y rotación inmediata a candidata lista (deuda pendiente: +{deuda_activa:.2f} USD)."
        )
    elif len(salidas_optimas) >= 1:
        sugerencias.append(
            f"IA Post-Cierre confirma {len(salidas_optimas)} cortes óptimos desde pico (caída extra evitada prom. {prom_bajada_post:.2f}%)."
        )
    elif len(rebotes_post) >= 2:
        sugerencias.append(
            f"IA Post-Cierre detectó {len(rebotes_post)} rebotes posteriores (+{prom_subida_post:.2f}%) manteniendo trailing desde pico y filtro 24h < +{TECHO_CAMBIO_24H_ENTRADA_PCT:.1f}%."
        )
    else:
        sugerencias.append(
            f"Sesión sincronizada V6.7 con entrada directa en candidatas listas (Top {MAX_MONEDAS_MESA_ROJA}), corte -{STOP_PERDIDA_AUTO_PCT:.2f}% con relevo inmediato y operación continua sin parar tras cumplir la meta."
        )

    sugerencias.append(
        f"Cooldown anti-recompra ({COOLDOWN_REENTRADA_MIN} min), veto tras {MAX_CORTES_ANTES_BLOQUEO_SPRINT} cortes y Vigilancia Post-Cierre IA (24h) activos."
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
            "rebotes_posteriores_al_corte": len(rebotes_post),
            "promedio_subida_post_cierre_pct": prom_subida_post,
            "promedio_bajada_post_cierre_pct": prom_bajada_post,
            "fallos_pase_asistente_jefe": fallos_pase,
            "fallos_trader_ejecucion": fallos_trader,
            "deuda_recuperacion_activa_usd": deuda_activa,
            "monedas_penalizadas_o_bloqueadas": len(monedas_con_cortes),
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

    ws1 = wb.create_sheet("1_GRUPO_TRADER_VERDE")
    c1 = ["Trader", "Estado", "Moneda", "Entrada ($)", "Actual ($)", "PnL Vivo ($)", "Piso ($)", "Escalón TP1 ($)", "Relevo", "Plan de Salida"]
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

    ws2 = wb.create_sheet("2_GRUPO_TRADER_ROJO")
    c2 = ["Trader", "Tramo / Estado", "Moneda", "% Vivo", "Entrada ($)", "Pico Subida ($)", "Max Subida %", "Retroceso Pico %", "Actual ($)", "Stop / Corte ($)", "A Recuperar ($)", "PnL Vivo ($)", "Atribución", "Paso +1 (Relevo)", "Plan Escalonado Dinámico"]
    _hdr(ws2, f"VIÑETA 2 • GRUPO TRADER ROJO (CORTE MÁX -{STOP_PERDIDA_AUTO_PCT:.2f}% + BLINDAJE +{BLINDAJE_PISO_REAL_PCT:.2f}% + ESCALONADA 40/30/30) • {data['actualizado_art']}", c2)
    for r_i, t in enumerate(data["vineta_2_grupo_trader_rojo"]["traders"], 4):
        vals = [
            t["trader"], t["estado"], t["ticker"], f"{t.get('fraccion_restante_pct', 100)}%",
            t["precio_entrada"], t["precio_maximo"], t["max_subida_pct"], t.get("retroceso_pico_pct", 0.0),
            t["precio_actual"], t["stop_loss"], t.get("deuda_recuperacion_usd", 0.0), t["pnl_op_actual_usd"],
            t.get("culpable_probable", "EN_REGLA"), t["siguiente_relevo"], t["plan_salida"]
        ]
        row_fill = fill_green if (float(t["pnl_op_actual_usd"]) > 0 or float(t.get("pnl_parcial_cobrado_op_usd", 0.0)) > 0) else fill_gold
        for c_i, v in enumerate(vals, 1):
            cell = ws2.cell(r_i, c_i, v)
            cell.fill, cell.border = row_fill, border
            cell.font = font_bold if c_i in (1, 3, 7, 11, 12, 13) else font_body

    ws3 = wb.create_sheet("3_MESA_LIMPIA_JEFE")
    c3 = ["Rama", "Moneda", "Aprobada Jefe", "Precio Ref ($)", "Var 24h %", "Dictamen / Respaldo"]
    _hdr(ws3, f"VIÑETA 3 • MESA ROJO PURA REVISADA (TOP {MAX_MONEDAS_MESA_ROJA} SIN FUGAS)", c3)
    fila_idx = 4
    for r in data["vineta_3_mesa_limpia_jefe"]["rojas"]:
        vals = ["ROJO_REVISADA", r["ticker"], "SÍ", r["precio_ref"], round(float(r["var_24h"]) / 100.0, 4), r["motivo_jefe"]]
        for c_i, val in enumerate(vals, 1):
            cell = ws3.cell(fila_idx, c_i, val)
            cell.fill, cell.border, cell.font = fill_red, border, font_body
            if c_i == 5:
                cell.number_format = "+0.00%;-0.00%;0.00%"
        fila_idx += 1

    ws4 = wb.create_sheet("4_APRENDIZAJE_CALCULADORA")
    c4 = ["Métrica / Parámetro IA", "Valor"]
    calc = data["vineta_4_aprendizaje_y_calculadora"]["calculadora_meta"]
    apr = data["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"]
    diag = apr.get("diagnostico_ia_salidas") or {}
    _hdr(ws4, f"VIÑETA 4 • CALCULADORA CONTINUA Y DIAGNÓSTICO IA • {data['actualizado_art']}", c4)
    filas_calc = [
        ("Versión Activa", VERSION_CODIGO),
        ("Modo Operación", f"EN VIVO CADA {SEGUNDOS_POLL_VIVO}s (Reporte cada {INTERVALO_REPORTE_MIN} min | Excel cada {INTERVALO_EXCEL_MIN} min | Nunca para al cumplir meta)"),
        ("Persistencia", "CONTINUIDAD ACUMULADA (Rotación inmediata si entra en pérdida hacia candidata lista)"),
        ("Selección Activa", f"Entrada directa lista revisada Asistente/Jefe (Top {MAX_MONEDAS_MESA_ROJA} | Var 24h < +{TECHO_CAMBIO_24H_ENTRADA_PCT:.1f}%)"),
        ("Corte Máximo / Blindaje", f"Corte máx -{STOP_PERDIDA_AUTO_PCT:.2f}% con relevo inmediato | Blindaje +{BLINDAJE_PISO_REAL_PCT:.2f}% | Veto tras {MAX_CORTES_ANTES_BLOQUEO_SPRINT} cortes"),
        ("Estrategia de Salida", "ESCALONADA 40/30/30 + trailing pico"),
        ("Capital Base Activo ($)", calc["capital_base_usd"]),
        ("Capital por Trader ($)", calc["capital_por_trader_usd"]),
        ("Meta Referencia Semanal ($)", calc["meta_semanal_usd"]),
        ("Ganancia Cobrada Cerrada ($)", calc["pnl_cerrado_sprint_usd"]),
        ("PnL Flotante en Vivo ($)", calc["pnl_vivo_simulado_usd"]),
        ("Ganancia Neta Semana ($)", calc["pnl_sprint_actual_usd"]),
        ("Deuda a Recuperar en Relevos ($)", calc.get("deuda_recuperacion_activa_usd", 0.0)),
        ("Faltante para Meta ($)", calc["faltante_para_meta_usd"]),
        ("Fallos Atribuidos a Pase Asistente/Jefe", diag.get("fallos_pase_asistente_jefe", 0)),
        ("Fallos Atribuidos a Trader Ejecución", diag.get("fallos_trader_ejecucion", 0)),
        ("Cobros / Cortes Registrados", apr.get("trades_cerrados", 0)),
        ("Sugerencia Principal IA", (apr.get("sugerencias_mejora") or [""])[0]),
    ]
    for r_i, (k, v) in enumerate(filas_calc, 4):
        ck = ws4.cell(r_i, 1, k)
        cv = ws4.cell(r_i, 2, v)
        ck.fill, cv.fill = fill_gold, fill_gold
        ck.border, cv.border = border, border
        ck.font, cv.font = font_bold, font_body

    ws5 = wb.create_sheet("5_EJECUCION_PRE_GATILLO")
    c5 = ["Hora Cierre", "Trader", "Moneda", "Tipo Salida", "Atribución", "Entrada ($)", "Pico Subida ($)", "Max Subida %", "Precio Salida ($)", "Rend %", "PnL ($)", "Detalle y Relevo"]
    _hdr(ws5, "VIÑETA 5 • HISTORIAL COMPLETO DE COBROS, CORTES Y ROTACIONES A RELEVO", c5)
    cierres = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"].get("cierres_sprint") or []
    if cierres:
        for idx_c, c in enumerate(reversed(cierres), 4):
            pnl_val = float(c.get("pnl_usd", 0.0))
            vals_c = [
                c.get("cerrada_en", ""), c.get("trader", ""), c.get("moneda", ""),
                c.get("tipo_salida", "CIERRE_TOTAL"), c.get("atribucion", "EN_REGLA"),
                c.get("precio_entrada", 0.0), c.get("precio_maximo_subida", 0.0),
                c.get("max_subida_pct", 0.0), c.get("precio_salida", 0.0),
                c.get("rend_cobrado_pct", 0.0), pnl_val,
                f"{c.get('motivo', '')} -> {c.get('rotada_a', '')}",
            ]
            r_fill = fill_green if pnl_val >= 0 else fill_red
            for c_i, v in enumerate(vals_c, 1):
                cell = ws5.cell(idx_c, c_i, v)
                cell.fill, cell.border = r_fill, border
                cell.font = font_bold if c_i in (2, 3, 4, 5, 10, 11) else font_body
    else:
        ws5.cell(4, 1, "Aún sin cobros parciales o finales registrados.")

    ws6 = wb.create_sheet("6_OBSERVACION_POST_CIERRE")
    c6 = [
        "Hora Cierre", "Trader", "Moneda", "Entrada Op ($)", "Precio Cierre Final ($)", "% Final",
        "Ganancia Total Op ($)", "Precio Vivo Post ($)", "Pico Post-Cierre ($)", "Max Subida Post %",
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
            es_rebote = "REBOTE" in str(o.get("veredicto_ia_salida", ""))
            row_fill = fill_gold if es_rebote else fill_blue
            for c_i, v in enumerate(vals_o, 1):
                cell = ws6.cell(idx_o, c_i, v)
                cell.fill, cell.border = row_fill, border
                cell.font = font_bold if c_i in (2, 3, 12, 13) else font_body
    else:
        ws6.cell(4, 1, "Sin monedas cerradas al 100% en observación por el momento.")

    ws7 = wb.create_sheet("7_BITACORA_PERDIDAS_IA")
    c7 = ["Hora", "Trader", "Moneda", "Entrada ($)", "Pico ($)", "Corte ($)", "Var %", "PnL ($)", "Por qué Hubo Pérdida y Qué Aprendió el Trader IA"]
    _hdr(ws7, "VIÑETA 7 • BITÁCORA DE PÉRDIDAS POR TRADER Y APRENDIZAJE PARA NO REPETIR", c7)
    bit_list = apr.get("bitacora_perdidas_y_acciones") or []
    if bit_list:
        for idx_b, b in enumerate(reversed(bit_list), 4):
            vals_b = [
                b.get("ts_art", ""), b.get("trader", ""), b.get("moneda", ""),
                b.get("precio_entrada", 0.0), b.get("precio_maximo", 0.0), b.get("precio_salida", 0.0),
                b.get("var_pct", 0.0), b.get("pnl_usd", 0.0),
                f"{b.get('causa_perdida_detallada', '')} | Aprendizaje: {b.get('aprendizaje_aplicado', '')}",
            ]
            for c_i, v in enumerate(vals_b, 1):
                cell = ws7.cell(idx_b, c_i, v)
                cell.fill, cell.border = fill_red, border
                cell.font = font_bold if c_i in (2, 3, 8) else font_body
    else:
        ws7.cell(4, 1, "Sin cortes con pérdida registrados.")

    ws8 = wb.create_sheet("8_HISTORIAL_MEJORAS_IA")
    c8 = ["Fecha y Hora (ART)", "Versión", "Detalle de la Mejora Aplicada", "Reglas Activas"]
    _hdr(ws8, "VIÑETA 8 • REGISTRO HISTÓRICO DE MEJORAS APLICADAS AL SISTEMA", c8)
    mej_list = apr.get("historial_mejoras_sistema") or []
    if mej_list:
        for idx_m, m in enumerate(reversed(mej_list), 4):
            vals_m = [
                m.get("ts_art", ""),
                m.get("version", ""),
                m.get("mejora_aplicada", ""),
                json.dumps(m.get("reglas_activas") or {}, ensure_ascii=False),
            ]
            for c_i, v in enumerate(vals_m, 1):
                cell = ws8.cell(idx_m, c_i, v)
                cell.fill, cell.border = fill_blue, border
                cell.font = font_bold if c_i == 2 else font_body
    else:
        ws8.cell(4, 1, "Sin mejoras registradas aún.")

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=12)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(68, max(13, max_len + 3))

    tmp_xlsx = f"{EXCEL_SALIDA_BETA}.tmp"
    wb.save(tmp_xlsx)
    os.replace(tmp_xlsx, EXCEL_SALIDA_BETA)
    return EXCEL_SALIDA_BETA


def _topic_id_valido() -> int | None:
    if not TELEGRAM_TOPIC_ID:
        return None
    try:
        tid = int(TELEGRAM_TOPIC_ID)
        return tid if tid > 0 else None
    except Exception:
        return None


def _trocear_mensaje_telegram(texto: str, limite: int = 3900) -> list[str]:
    if len(texto) <= limite:
        return [texto]
    partes = []
    actual = ""
    for linea in texto.split("\n"):
        candidata = f"{actual}\n{linea}" if actual else linea
        if len(candidata) <= limite:
            actual = candidata
        else:
            if actual:
                partes.append(actual)
            while len(linea) > limite:
                partes.append(linea[:limite])
                linea = linea[limite:]
            actual = linea
    if actual:
        partes.append(actual)
    return partes


def enviar_telegram(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not texto:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    tid = _topic_id_valido()

    for chunk in _trocear_mensaje_telegram(texto, limite=3900):
        payload = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": chunk,
            "parse_mode": "HTML",
            "disable_web_page_preview": True,
        }
        if tid is not None:
            payload["message_thread_id"] = tid
        try:
            r = HTTP_SESSION.post(url, json=payload, timeout=15)
            res = r.json() if r.content else {}
            if not res.get("ok"):
                payload_plain = {k: v for k, v in payload.items() if k != "parse_mode"}
                payload_plain["text"] = re.sub(r"<[^>]+>", "", chunk)
                r2 = HTTP_SESSION.post(url, json=payload_plain, timeout=15)
                res2 = r2.json() if r2.content else {}
                if not res2.get("ok"):
                    print(f"⚠️ Error Telegram: {res2.get('description') or res.get('description')}")
        except Exception as e:
            print(f"⚠️ Error enviando mensaje a Telegram: {e}")


def enviar_telegram_documento(ruta: str, caption: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(ruta):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    data = {
        "chat_id": TELEGRAM_CHAT_ID,
        "caption": caption[:1020],
        "parse_mode": "HTML",
    }
    tid = _topic_id_valido()
    if tid is not None:
        data["message_thread_id"] = str(tid)
    try:
        with open(ruta, "rb") as doc:
            r = HTTP_SESSION.post(url, data=data, files={"document": doc}, timeout=25)
            res = r.json() if r.content else {}
            if not res.get("ok"):
                print(f"⚠️ Error enviando Excel a Telegram: {res.get('description')}")
    except Exception as e:
        print(f"⚠️ Error adjuntando Excel a Telegram: {e}")


def construir_resumen_10m(data: dict) -> str:
    ts = data.get("actualizado_art", "")
    calc = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("calculadora_meta", {})
    apr = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("aprendizaje", {})
    diag = apr.get("diagnostico_ia_salidas") or {}
    v2 = data.get("vineta_2_grupo_trader_rojo", {}).get("traders", [])
    mesa_rojas = data.get("vineta_3_mesa_limpia_jefe", {}).get("rojas", [])
    obs_post = data.get("vineta_5_ejecucion_pre_gatillo_y_ganancias", {}).get("monedas_en_observacion_post_cierre") or []
    bitacora = apr.get("bitacora_perdidas_y_acciones") or []

    meta_usd = float(calc.get("meta_semanal_usd", META_SEMANAL_USD))
    cerrado_usd = round(float(calc.get("pnl_cerrado_sprint_usd", 0.0)), 2)
    flotante_usd = round(float(calc.get("pnl_vivo_simulado_usd", 0.0)), 2)
    ganancia_actual_usd = round(float(calc.get("pnl_sprint_actual_usd", 0.0)), 2)
    deuda_rec_usd = round(float(calc.get("deuda_recuperacion_activa_usd", 0.0)), 2)
    faltante_usd = round(max(0.0, meta_usd - ganancia_actual_usd), 2)

    lineas_traders = []
    for t in v2[:3]:
        nombre = html.escape(str(t.get("trader") or "TRADER_ROJO"))
        tk = str(t.get("ticker") or "—")
        if not tk or tk == "—":
            lineas_traders.append(
                f"• <b>{nombre}</b>: <code>{html.escape(str(t.get('estado') or 'LISTO'))}</code> | "
                f"Paso +1: <code>{html.escape(str(t.get('siguiente_relevo') or '—'))}</code>"
            )
            continue
        frac_pct = int(t.get("fraccion_restante_pct", 100))
        ya_cob = round(float(t.get("pnl_parcial_cobrado_op_usd", 0.0)), 2)
        deuda_op = round(float(t.get("deuda_recuperacion_usd", 0.0)), 2)
        atrib = html.escape(str(t.get("culpable_probable") or "EN_REGLA"))
        paso1 = html.escape(str(t.get("siguiente_relevo") or "—"))
        paso2 = html.escape(str(t.get("proxima_vista") or "—"))
        p_ent = formatear_precio(float(t.get("precio_entrada", 0.0)))
        p_act = formatear_precio(float(t.get("precio_actual", 0.0)))
        p_stop = formatear_precio(float(t.get("stop_loss", 0.0)))
        max_sub = round(float(t.get("max_subida_pct", 0.0)), 2)
        ret_pico = round(float(t.get("retroceso_pico_pct", 0.0)), 2)
        pnl_op = round(float(t.get("pnl_op_actual_usd", 0.0)), 2)
        var_pct = round(float(t.get("var_vs_entrada_pct", 0.0)), 2)
        lec_5m = html.escape(str(t.get("lectura_tecnica_5m") or ""))

        extra_parcial = f" | Cobrado parcial: <b>+{ya_cob:.2f} USD</b>" if ya_cob > 0 else ""
        extra_deuda = f" | A recuperar: <b>+{deuda_op:.2f} USD</b>" if deuda_op > 0 else ""
        lineas_traders.append(
            f"• <b>{nombre}</b> (<code>{html.escape(tk)}</code> • <b>{frac_pct}% activo</b> • <code>{atrib}</code>): "
            f"Ent <code>{html.escape(p_ent)}</code> → Vivo <code>{html.escape(p_act)}</code> (Pico +{max_sub:.2f}% | vs Pico {ret_pico:.2f}%) | "
            f"PnL vivo: <b>{pnl_op:+.2f} USD</b> ({var_pct:+.2f}%){extra_parcial}{extra_deuda}\n"
            f"   ↳ Stop / Corte máx -{STOP_PERDIDA_AUTO_PCT:.2f}%: <code>{html.escape(p_stop)}</code> | {lec_5m}\n"
            f"   ↳ Paso +1: <code>{paso1}</code> | Paso +2: <code>{paso2}</code>"
        )

    cuerpo_traders = "\n".join(lineas_traders) if lineas_traders else "• Cargando monedas ROJO pre-explosión..."

    top10_txt = ", ".join(f"<code>{html.escape(str(m.get('ticker') or ''))}</code>" for m in mesa_rojas[:10])
    bloque_mesa = f"\n\n🗂️ <b>Mesa ROJO Pre-Explosión (Top {len(mesa_rojas[:10])}):</b> {top10_txt}" if top10_txt else ""

    bloque_bitacora = ""
    if bitacora:
        ult_b = bitacora[-2:]
        lineas_b = [
            f"• <b>{html.escape(str(b.get('trader') or ''))}</b> <code>{html.escape(str(b.get('moneda') or ''))}</code>: "
            f"Ent <code>{html.escape(formatear_precio(float(b.get('precio_entrada', 0.0))))}</code> → "
            f"Corte <code>{html.escape(formatear_precio(float(b.get('precio_salida', 0.0))))}</code> "
            f"(<b>{float(b.get('pnl_usd', 0.0)):+.2f} USD</b>) | {html.escape(str(b.get('causa_perdida_detallada', ''))[:140])}"
            for b in reversed(ult_b)
        ]
        bloque_bitacora = "\n\n📋 <b>Bitácora de pérdidas y aprendizaje IA:</b>\n" + "\n".join(lineas_b)

    bloque_obs = ""
    if obs_post:
        ultimas_obs = obs_post[-3:]
        lineas_obs = [
            f"• <code>{html.escape(o['moneda'])}</code> (total op +{o['pnl_cobrado_usd']:.2f} USD): "
            f"post-cierre <b>{o['var_actual_post_pct']:+.2f}%</b> (pico +{o['max_subida_post_pct']:.2f}%) → {html.escape(o['veredicto_ia_salida'])}"
            for o in reversed(ultimas_obs)
        ]
        bloque_obs = "\n\n👁️ <b>Observación Post-Cierre IA (últimas salidas):</b>\n" + "\n".join(lineas_obs)

    estado_meta = (
        "🏆 <b>META SEMANAL SUPERADA:</b> Sigue operando y sumando sin detenerse."
        if ganancia_actual_usd >= meta_usd
        else f"🎯 Falta para meta ({meta_usd:.0f} USD): <b>{faltante_usd:.2f} USD</b> (opera continuo hasta cumplir y superar)"
    )

    return (
        f"📡 <b>REPORTE CADA {INTERVALO_REPORTE_MIN} MIN • V6.7 SINCRONIZADO PRE-EXPLOSIÓN</b> • <code>{html.escape(ts)}</code>\n"
        f"💰 Ganancia neta: <b>{ganancia_actual_usd:+.2f} USD</b> (Cobrado: <b>{cerrado_usd:+.2f}</b> | Vivo: <b>{flotante_usd:+.2f}</b> | A recuperar: <b>+{deuda_rec_usd:.2f}</b>)\n"
        f"{estado_meta}\n\n"
        f"🔴 <b>Traders en vivo (Mesa ROJO Top {MAX_MONEDAS_MESA_ROJA} • Corte máx -{STOP_PERDIDA_AUTO_PCT:.2f}% + Relevo inmediato • 40/30/30):</b>\n"
        f"{cuerpo_traders}"
        f"{bloque_mesa}"
        f"{bloque_bitacora}"
        f"{bloque_obs}\n\n"
        f"🧠 <b>Atribución acumulada:</b> Pase/Jefe <b>{diag.get('fallos_pase_asistente_jefe', 0)}</b> | Trader <b>{diag.get('fallos_trader_ejecucion', 0)}</b> | Eventos: <b>{apr.get('trades_cerrados', 0)}</b>"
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
        "version_activa": VERSION_CODIGO,
        "meta_sprint_usd": float(calc.get("meta_semanal_usd", META_SEMANAL_USD)),
        "pnl_cerrado_usd": float(calc.get("pnl_cerrado_sprint_usd", 0.0)),
        "pnl_vivo_actual_usd": float(calc.get("pnl_sprint_actual_usd", 0.0)),
        "deuda_recuperacion_activa_usd": float(calc.get("deuda_recuperacion_activa_usd", 0.0)),
        "cierres_hoy": len(cierres_hoy),
        "diagnostico_ia_salidas": diag,
        "sugerencias_mejora": sugerencias,
    }

    try:
        _escribir_json_atomico(JSON_DIARIO_BETA, reporte_diario)
    except Exception as e:
        print(f"⚠️ Error guardando reporte diario: {e}")

    if enviar_tg:
        sug_txt = "\n".join(f"• {html.escape(s)}" for s in sugerencias)
        msg = (
            f"📘 <b>REPORTE DIARIO IA • TRADER IA BETA V6.7</b> ({html.escape(fecha_hoy)})\n"
            f"💰 Cobrado acumulado: <b>{reporte_diario['pnl_cerrado_usd']:+.2f} USD</b> | "
            f"Neto semana: <b>{reporte_diario['pnl_vivo_actual_usd']:+.2f} USD</b> | "
            f"A recuperar: <b>+{reporte_diario['deuda_recuperacion_activa_usd']:.2f} USD</b>\n"
            f"✅ Eventos hoy: <b>{len(cierres_hoy)}</b> | "
            f"Pase/Jefe: <b>{diag.get('fallos_pase_asistente_jefe', 0)}</b> | "
            f"Trader: <b>{diag.get('fallos_trader_ejecucion', 0)}</b>\n\n"
            f"🧠 <b>Análisis de Mejora IA:</b>\n{sug_txt}"
        )
        enviar_telegram(msg)

    return reporte_diario


def guardar_archivos_estado(salida: dict, aprendizaje: dict) -> str:
    try:
        _escribir_json_atomico(JSON_ESTADO_BETA, salida)
        _escribir_json_atomico(JSON_APRENDIZAJE_BETA, aprendizaje)
    except Exception as e:
        print(f"⚠️ Error guardando JSONs: {e}")
    return generar_excel_beta(salida)


def main():
    inicio = ahora_art()
    sello_ts = inicio.strftime("%Y%m%d_%H%M%S")
    ts_inicio_art = inicio.strftime("%Y-%m-%d %H:%M:%S ART")

    aprendizaje_cargado = cargar_aprendizaje_con_respaldo()
    ejecutar_reset = debe_reiniciar_limpio(aprendizaje_cargado)
    respaldar_y_reiniciar_archivos_sesion(sello_ts, ejecutar_reset)

    aprendizaje = inicializar_estado_aprendizaje(aprendizaje_cargado, ejecutar_reset)
    mejora_nueva_registrada = registrar_mejora_en_historial(aprendizaje, ts_inicio_art)

    print(
        f"🚀 INICIANDO TRADER IA AUTÓNOMO BETA V6.7 SINCRONIZADO (CONTINUIDAD_GANANCIAS={'SÍ' if not ejecutar_reset else 'RESET_MANUAL'} + "
        f"ENTRADA_DIRECTA_LISTA={'SÍ' if not EXIGIR_CONFIRMACION_TECNICA_ENTRADA else 'FILTRADA'} + "
        f"CORTE_CON_RELEVO_INMEDIATO=-{STOP_PERDIDA_AUTO_PCT:.2f}% + OPERACION_CONTINUA_TRAS_META=SÍ) - {ts_inicio_art}"
    )

    if mejora_nueva_registrada:
        try:
            _escribir_json_atomico(JSON_APRENDIZAJE_BETA, aprendizaje)
        except Exception:
            pass
        enviar_telegram(
            f"🛠️ <b>MEJORA REGISTRADA • {html.escape(VERSION_CODIGO)}</b>\n"
            f"• {html.escape(DESCRIPCION_MEJORA_V67)}"
        )

    cerebro = cargar_json(JSON_CEREBRO_CENTRAL)
    estado_mc = cargar_json(JSON_ESTADO_CENTRAL)
    pool_verde_json = cargar_json(JSON_POOL_VERDE)
    candidatas_excel, monedas_vetadas = cargar_respaldo_excel_maestro(ejecutar_reset)
    rojas_auditoria_xlsx = cargar_rojas_auditoria_pre_explosion()

    # Al iniciar, rota únicamente las posiciones abiertas que estén en pérdida (sin tocar ganancias ni historial)
    precios_iniciales = obtener_precios_spot()
    eventos_rotacion_inicio = rotar_posiciones_abiertas_en_perdida(aprendizaje, precios_iniciales)
    if eventos_rotacion_inicio:
        try:
            _escribir_json_atomico(JSON_APRENDIZAJE_BETA, aprendizaje)
        except Exception:
            pass
        enviar_telegram("🔄 <b>ROTACIÓN LIMPIA AL INICIAR • TRADER IA BETA V6.7</b>\n" + "\n".join(eventos_rotacion_inicio))

    fin_sesion = time.time() + (DURACION_SESION_MIN * 60 if MODO_CONTINUO_VIVO else 0)
    ultimo_bloque_reporte = -1
    ultimo_bloque_excel = -1
    ultimo_dia_diario = ""
    primera_vuelta = True
    ultimo_estado_guardado = None

    while True:
        ciclo_ts = time.time()
        ahora = ahora_art()

        try:
            precios_vivo = precios_iniciales if (primera_vuelta and precios_iniciales) else obtener_precios_spot()
            if precios_vivo:
                salida, eventos_vivo = ejecutar_ciclo_en_vivo(
                    cerebro=cerebro,
                    estado_mc=estado_mc,
                    pool_verde_json=pool_verde_json,
                    candidatas_excel=candidatas_excel,
                    rojas_auditoria_xlsx=rojas_auditoria_xlsx,
                    monedas_vetadas=monedas_vetadas,
                    precios_vivo=precios_vivo,
                    aprendizaje=aprendizaje,
                )
                ultimo_estado_guardado = salida

                min_del_dia = (ahora.hour * 60) + ahora.minute
                bloque_reporte_actual = min_del_dia // max(1, INTERVALO_REPORTE_MIN)
                toca_reporte = (bloque_reporte_actual != ultimo_bloque_reporte)

                bloque_excel_actual = min_del_dia // max(1, INTERVALO_EXCEL_MIN)
                toca_excel_intervalo = (bloque_excel_actual != ultimo_bloque_excel) and (not primera_vuelta)
                toca_excel = toca_excel_intervalo or ENVIAR_EXCEL_CADA_CORRIDA or (primera_vuelta and ENVIAR_EXCEL_AHORA)

                aprendizaje = registrar_aprendizaje_tick(aprendizaje, salida, registrar_obs=toca_reporte)
                salida["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"] = aprendizaje

                if eventos_vivo:
                    guardar_archivos_estado(salida, aprendizaje)
                    enviar_telegram("⚡ <b>EJECUCIÓN EN VIVO • TRADER IA BETA V6.7</b>\n" + "\n".join(eventos_vivo))

                if toca_reporte:
                    ultimo_bloque_reporte = bloque_reporte_actual
                    guardar_archivos_estado(salida, aprendizaje)
                    enviar_telegram(construir_resumen_10m(salida))

                    hoy_str = ahora.strftime("%Y-%m-%d")
                    toca_diario = (ahora.hour >= 22 and hoy_str != ultimo_dia_diario) or (primera_vuelta and ENVIAR_REPORTE_DIARIO)
                    generar_y_enviar_reporte_diario(salida, aprendizaje, enviar_tg=toca_diario)
                    if toca_diario:
                        ultimo_dia_diario = hoy_str

                if toca_excel:
                    ultimo_bloque_excel = bloque_excel_actual
                    ruta_xl = guardar_archivos_estado(salida, aprendizaje)
                    enviar_telegram_documento(
                        ruta_xl,
                        f"📊 <b>{html.escape(EXCEL_SALIDA_BETA)}</b> • Cada {INTERVALO_EXCEL_MIN} min ({salida['actualizado_art']})."
                    )

                primera_vuelta = False
        except Exception as e:
            print(f"⚠️ Error controlado en ciclo vivo ({ahora.strftime('%H:%M:%S')} ART): {e}")
            traceback.print_exc()
            try:
                _escribir_json_atomico(JSON_APRENDIZAJE_BETA, aprendizaje)
            except Exception:
                pass

        if not MODO_CONTINUO_VIVO or time.time() >= fin_sesion:
            break

        if (ahora.second < SEGUNDOS_POLL_VIVO) and (int(time.time()) % 60 < SEGUNDOS_POLL_VIVO):
            cerebro = cargar_json(JSON_CEREBRO_CENTRAL) or cerebro
            estado_mc = cargar_json(JSON_ESTADO_CENTRAL) or estado_mc
            pool_verde_json = cargar_json(JSON_POOL_VERDE) or pool_verde_json
            rojas_auditoria_xlsx = cargar_rojas_auditoria_pre_explosion() or rojas_auditoria_xlsx

        espera = max(1.0, SEGUNDOS_POLL_VIVO - (time.time() - ciclo_ts))
        time.sleep(espera)

    if ultimo_estado_guardado is not None:
        try:
            guardar_archivos_estado(ultimo_estado_guardado, aprendizaje)
        except Exception:
            pass

    print(f"✅ Sesión en vivo V6.7 finalizada ({ahora_art().strftime('%Y-%m-%d %H:%M:%S')} ART).")


if __name__ == "__main__":
    main()
