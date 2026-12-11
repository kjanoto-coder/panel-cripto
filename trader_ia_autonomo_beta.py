#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTONOMO BETA - v6.8 (BETA-6.8-QUIRURGICO-PREGATILLO-RELEVO)
================================================================================
Motor autonomo de analisis y ejecucion/simulacion en mercado SPOT (sin apalancamiento)
con arquitectura modular para:
  1. MODO QUIRURGICO: filtros estrictos de liquidez, spread/volatilidad, cierre de
     velas confirmadas y seleccion selectiva de entradas.
  2. MOTOR PREGATILLO: evaluacion previa de compresion/momentum y confirmacion de
     gatillo antes de comprometer capital.
  3. SISTEMA DE RELEVO: traspaso ordenado de estado, custodia/seguimiento, rotacion
     de cupos, persistencia atomica (JSON/Excel) y notificaciones a Telegram.

Reglas de riesgo por defecto:
  - Solo SPOT (SPOT_ONLY)
  - Perdida maxima por operacion: -0.30%
  - Escudo breakeven: +0.20%
  - Corte doble / limite de cortes de stop: maximo 2 cortes
"""

from __future__ import annotations

import os
import re
import sys
import json
import math
import time
import html
import hashlib
import logging
import tempfile
from dataclasses import dataclass, field, asdict
from datetime import datetime, timezone, timedelta
from typing import Dict, Any, List, Optional, Tuple

import requests

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ==============================================================================
# 1. CONFIGURACION GLOBAL Y CONSTANTES DE SISTEMA
# ==============================================================================
VERSION_TAG = "BETA-6.8-QUIRURGICO-PREGATILLO-RELEVO"
TZ_ART = timezone(timedelta(hours=-3))

BINANCE_ENDPOINTS = [
    "https://api.binance.com",
    "https://data-api.binance.vision",
]
DEFAULT_NETLIFY_URL = "https://gregarious-frangollo-0346c5.netlify.app"

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or "-1003937091631").strip()
TELEGRAM_TOPIC_ID = int((os.getenv("TELEGRAM_TOPIC_ID") or "33812").strip() or "33812")

ESTADO_FILE = os.getenv("TRADER_IA_ESTADO_FILE", "estado_trader_ia_v6_8.json").strip()
HISTORIAL_FILE = os.getenv("TRADER_IA_HISTORIAL_FILE", "historial_trader_ia_v6_8.json").strip()
EXCEL_REPORTE_FILE = os.getenv("TRADER_IA_EXCEL_FILE", "REPORTE_TRADER_IA_V6_8.xlsx").strip()


def _sanitizar_ruta(nombre: str, defecto: str) -> str:
    limpio = re.sub(r'[\x00-\x1f<>:"|?*]', "_", (nombre or "").strip())
    return limpio or defecto


ESTADO_FILE = _sanitizar_ruta(ESTADO_FILE, "estado_trader_ia_v6_8.json")
HISTORIAL_FILE = _sanitizar_ruta(HISTORIAL_FILE, "historial_trader_ia_v6_8.json")
EXCEL_REPORTE_FILE = _sanitizar_ruta(EXCEL_REPORTE_FILE, "REPORTE_TRADER_IA_V6_8.xlsx")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("TraderIA_V6_8")


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def ahora_utc() -> datetime:
    return datetime.now(timezone.utc)


def a_float(val: Any, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else default
    s = str(val).strip().replace("%", "").replace("$", "").replace(",", ".")
    if not s or s.upper() in {"N/A", "NA", "NONE", "NULL", "-"}:
        return default
    try:
        f = float(s)
        return f if math.isfinite(f) else default
    except ValueError:
        return default


def normalizar_par(raw: str) -> str:
    limpio = re.sub(r"[^A-Za-z0-9]", "", (raw or "").upper())
    if not limpio:
        return ""
    if limpio.endswith("USDT"):
        return limpio
    return f"{limpio}USDT"


def escribir_json_atomico(ruta: str, payload: Dict[str, Any]) -> bool:
    """Escribe JSON de forma atomica mediante archivo temporal + fsync + os.replace."""
    try:
        carpeta = os.path.dirname(os.path.abspath(ruta)) or "."
        os.makedirs(carpeta, exist_ok=True)
        fd, tmp_path = tempfile.mkstemp(prefix=".tmp_v68_", suffix=".json", dir=carpeta)
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(payload, fh, ensure_ascii=False, indent=2, default=str)
                fh.flush()
                os.fsync(fh.fileno())
            os.replace(tmp_path, ruta)
            return True
        except Exception:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
            raise
    except Exception as exc:
        logger.error("Error escribiendo JSON atomico en %s: %s", ruta, exc)
        return False


def cargar_json_seguro(ruta: str, defecto: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    base = dict(defecto) if defecto is not None else {}
    if not ruta or not os.path.exists(ruta):
        return base
    try:
        with open(ruta, "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else base
    except Exception as exc:
        logger.warning("No se pudo leer %s (%s). Se usa estado por defecto.", ruta, exc)
        return base


# ==============================================================================
# 2. CONFIGURACION DE ESTRATEGIA Y MODULOS V6.8
# ==============================================================================
@dataclass
class ConfiguracionV68:
    version_tag: str = VERSION_TAG
    mercado_modo: str = "SPOT_ONLY"
    live_orders_enabled: bool = False  # False = simulacion/auditoria segura por defecto

    # Reglas de riesgo nucleares
    max_loss_pct: float = -0.30
    breakeven_shield_pct: float = 0.20
    max_stop_cuts: int = 2
    max_posiciones_activas: int = 2

    # Parametros MODO QUIRURGICO
    min_quote_volume_24h: float = 2_000_000.0
    max_spread_pct: float = 0.25
    min_score_quirurgico: float = 65.0
    requerir_vela_cerrada: bool = True

    # Parametros MOTOR PREGATILLO
    pregatillo_enabled: bool = True
    bb_ancho_max_pct: float = 8.5
    rsi_min_pregatillo: float = 48.0
    rsi_max_pregatillo: float = 72.0
    min_impulso_pregatillo_pct: float = 0.15
    confirmacion_gatillo_pct: float = 0.20

    # Parametros SISTEMA DE RELEVO
    relevo_enabled: bool = True
    relevo_min_ganancia_pct: float = 0.35
    relevo_rotar_en_estancamiento_ciclos: int = 6
    web_dashboard_url: str = DEFAULT_NETLIFY_URL


# ==============================================================================
# 3. CLIENTE DE MERCADO (BINANCE / BINANCE VISION) E INDICADORES TECNICOS
# ==============================================================================
class ClienteMercadoSpot:
    """Consulta precios, tickers 24h y klines en Binance con respaldo y reintentos."""

    def __init__(self, endpoints: Optional[List[str]] = None, timeout: int = 12, max_retries: int = 3):
        self.endpoints = endpoints or BINANCE_ENDPOINTS
        self.timeout = timeout
        self.max_retries = max_retries
        self.session = requests.Session()
        self.errores_red: List[str] = []

    def _get_json(self, path: str, params: Optional[Dict[str, Any]] = None) -> Tuple[Optional[Any], str]:
        ultimo_error = "sin_respuesta"
        for base in self.endpoints:
            url = f"{base.rstrip('/')}{path}"
            for intento in range(1, self.max_retries + 1):
                try:
                    resp = self.session.get(url, params=params, timeout=self.timeout)
                    if resp.status_code == 429:
                        espera = min(8.0, 1.5 * (2 ** (intento - 1)))
                        time.sleep(espera)
                        ultimo_error = f"429 en {base}"
                        continue
                    resp.raise_for_status()
                    return resp.json(), base
                except Exception as exc:
                    ultimo_error = f"{base} (intento {intento}): {exc}"
                    time.sleep(0.4 * intento)
        self.errores_red.append(ultimo_error)
        return None, ""

    def obtener_ticker_24h(self, symbol: str) -> Tuple[Optional[Dict[str, Any]], str]:
        par = normalizar_par(symbol)
        data, fuente = self._get_json("/api/v3/ticker/24hr", {"symbol": par})
        if isinstance(data, dict) and "lastPrice" in data:
            return data, fuente
        return None, ""

    def obtener_klines(self, symbol: str, interval: str = "5m", limit: int = 120) -> Tuple[List[Dict[str, float]], str]:
        par = normalizar_par(symbol)
        raw, fuente = self._get_json("/api/v3/klines", {"symbol": par, "interval": interval, "limit": limit})
        if not isinstance(raw, list) or not raw:
            return [], ""
        velas: List[Dict[str, float]] = []
        for k in raw:
            if isinstance(k, list) and len(k) >= 6:
                velas.append({
                    "open_time": a_float(k[0]),
                    "open": a_float(k[1]),
                    "high": a_float(k[2]),
                    "low": a_float(k[3]),
                    "close": a_float(k[4]),
                    "volume": a_float(k[5]),
                    "close_time": a_float(k[6]) if len(k) > 6 else 0.0,
                })
        return velas, fuente


class IndicadoresTecnicos:
    """Calculo de EMAs (7, 25, 99), RSI, MACD y Bandas de Bollinger sobre velas confirmadas."""

    @staticmethod
    def ema(values: List[float], period: int) -> List[float]:
        if not values or period <= 0:
            return []
        k = 2.0 / (period + 1.0)
        out = [values[0]]
        for v in values[1:]:
            out.append((v * k) + (out[-1] * (1.0 - k)))
        return out

    @staticmethod
    def rsi(closes: List[float], period: int = 14) -> float:
        if len(closes) <= period:
            return 50.0
        gains: List[float] = []
        losses: List[float] = []
        for i in range(1, len(closes)):
            diff = closes[i] - closes[i - 1]
            gains.append(max(diff, 0.0))
            losses.append(max(-diff, 0.0))
        avg_gain = sum(gains[-period:]) / period
        avg_loss = sum(losses[-period:]) / period
        if avg_loss == 0.0:
            return 100.0 if avg_gain > 0 else 50.0
        rs = avg_gain / avg_loss
        return 100.0 - (100.0 / (1.0 + rs))

    @staticmethod
    def macd(closes: List[float], fast: int = 12, slow: int = 26, signal: int = 9) -> Dict[str, float]:
        if len(closes) < slow + signal:
            return {"macd": 0.0, "signal": 0.0, "hist": 0.0}
        ema_fast = IndicadoresTecnicos.ema(closes, fast)
        ema_slow = IndicadoresTecnicos.ema(closes, slow)
        n = min(len(ema_fast), len(ema_slow))
        macd_line = [ema_fast[-n + i] - ema_slow[-n + i] for i in range(n)]
        signal_line = IndicadoresTecnicos.ema(macd_line, signal)
        m_val = macd_line[-1]
        s_val = signal_line[-1]
        return {"macd": m_val, "signal": s_val, "hist": m_val - s_val}

    @staticmethod
    def bollinger_width_pct(closes: List[float], period: int = 20, mult: float = 2.0) -> float:
        if len(closes) < period:
            return 999.0
        ventana = closes[-period:]
        media = sum(ventana) / period
        if media <= 0:
            return 999.0
        varianzas = [(x - media) ** 2 for x in ventana]
        desvio = math.sqrt(sum(varianzas) / period)
        upper = media + mult * desvio
        lower = media - mult * desvio
        return ((upper - lower) / media) * 100.0

    @classmethod
    def evaluar_serie(cls, velas: List[Dict[str, float]], requerir_cerrada: bool = True) -> Dict[str, Any]:
        serie = velas[:-1] if (requerir_cerrada and len(velas) > 2) else velas
        if not serie:
            return {"ok": False}
        closes = [v["close"] for v in serie if v["close"] > 0]
        highs = [v["high"] for v in serie if v["high"] > 0]
        lows = [v["low"] for v in serie if v["low"] > 0]
        vols = [v["volume"] for v in serie]
        if len(closes) < 5:
            return {"ok": False}

        ema7 = cls.ema(closes, 7)[-1]
        ema25 = cls.ema(closes, 25)[-1] if len(closes) >= 25 else closes[-1]
        ema99 = cls.ema(closes, 99)[-1] if len(closes) >= 99 else closes[-1]
        rsi_val = cls.rsi(closes, 14)
        macd_data = cls.macd(closes)
        bb_pct = cls.bollinger_width_pct(closes, 20, 2.0)

        ultimo_cierre = closes[-1]
        cierre_prev = closes[-2] if len(closes) >= 2 else ultimo_cierre
        impulso_vela_pct = ((ultimo_cierre - cierre_prev) / cierre_prev * 100.0) if cierre_prev > 0 else 0.0

        vol_actual = vols[-1] if vols else 0.0
        vol_prom_20 = (sum(vols[-21:-1]) / min(20, len(vols[-21:-1]))) if len(vols) > 1 else vol_actual
        ratio_vol = (vol_actual / vol_prom_20) if vol_prom_20 > 0 else 1.0

        rango_pct = ((max(highs[-10:]) - min(lows[-10:])) / min(lows[-10:]) * 100.0) if len(highs) >= 10 and min(lows[-10:]) > 0 else 0.0

        return {
            "ok": True,
            "velas_usadas": len(serie),
            "vela_abierta_excluida": bool(requerir_cerrada and len(velas) > 2),
            "precio_cierre": ultimo_cierre,
            "ema_7": ema7,
            "ema_25": ema25,
            "ema_99": ema99,
            "rsi_14": rsi_val,
            "macd": macd_data["macd"],
            "macd_signal": macd_data["signal"],
            "macd_hist": macd_data["hist"],
            "bb_ancho_pct": bb_pct,
            "impulso_vela_pct": impulso_vela_pct,
            "ratio_volumen": ratio_vol,
            "rango_10_pct": rango_pct,
        }


# ==============================================================================
# 4. MEJORAS V6.8: MODO QUIRURGICO, MOTOR PREGATILLO Y SISTEMA DE RELEVO
# ==============================================================================
class MotorQuirurgicoV68:
    """
    MEJORA 1 - MODO QUIRURGICO (BETA-6.8-QUIRURGICO):
    Filtra el ruido del mercado con criterios estrictos antes de considerar entrada:
      - Liquidez minima en 24h (quoteVolume)
      - Spread estimado controlado (high/low relativo y profundidad)
      - Alineacion de EMAs (7/25/99) y momentum limpio sin sobreextension extrema
      - Puntaje quirurgico compuesto (0 a 100)
    """

    def __init__(self, cfg: ConfiguracionV68):
        self.cfg = cfg

    def auditar_candidato(self, symbol: str, ticker_24h: Dict[str, Any], tech: Dict[str, Any]) -> Dict[str, Any]:
        par = normalizar_par(symbol)
        precio = a_float(ticker_24h.get("lastPrice")) or a_float(tech.get("precio_cierre"))
        quote_vol = a_float(ticker_24h.get("quoteVolume"))
        high_24h = a_float(ticker_24h.get("highPrice"))
        low_24h = a_float(ticker_24h.get("lowPrice"))
        spread_aprox_pct = ((high_24h - low_24h) / precio * 100.0) if (precio > 0 and high_24h >= low_24h) else 99.0
        # Estimacion conservadora de micro-spread intradia
        micro_spread_pct = min(spread_aprox_pct * 0.03, 1.0)

        motivos_rechazo: List[str] = []
        score = 0.0

        if precio <= 0 or not tech.get("ok"):
            motivos_rechazo.append("DATOS_INCOMPLETOS")
        else:
            if quote_vol >= self.cfg.min_quote_volume_24h:
                score += 30.0
            else:
                motivos_rechazo.append(f"LIQUIDEZ_BAJA({quote_vol:.0f}<{self.cfg.min_quote_volume_24h:.0f})")

            if micro_spread_pct <= self.cfg.max_spread_pct:
                score += 20.0
            else:
                motivos_rechazo.append(f"SPREAD_ALTO({micro_spread_pct:.2f}%)")

            ema7 = a_float(tech.get("ema_7"))
            ema25 = a_float(tech.get("ema_25"))
            ema99 = a_float(tech.get("ema_99"))
            if precio >= ema7 and ema7 >= ema25:
                score += 25.0
            elif precio >= ema25:
                score += 12.0
            else:
                motivos_rechazo.append("PRECIO_BAJO_EMA25")

            if ema99 <= 0 or precio >= ema99 * 0.985:
                score += 10.0

            rsi_val = a_float(tech.get("rsi_14"), 50.0)
            hist_macd = a_float(tech.get("macd_hist"))
            ratio_vol = a_float(tech.get("ratio_volumen"), 1.0)

            if 45.0 <= rsi_val <= 74.0:
                score += 10.0
            elif rsi_val > 74.0:
                motivos_rechazo.append(f"RSI_SOBREEXTENDIDO({rsi_val:.1f})")

            if hist_macd >= 0 and ratio_vol >= 1.0:
                score += 5.0

        aprobado = (len(motivos_rechazo) == 0) and (score >= self.cfg.min_score_quirurgico)
        return {
            "par": par,
            "precio": precio,
            "quote_volume_24h": quote_vol,
            "micro_spread_pct": round(micro_spread_pct, 4),
            "score_quirurgico": round(score, 2),
            "aprobado_quirurgico": aprobado,
            "motivos_rechazo": motivos_rechazo,
        }


class MotorPregatilloV68:
    """
    MEJORA 2 - MOTOR PREGATILLO (BETA-6.8-PREGATILLO):
    Opera en dos tiempos para evitar compras impulsivas en velas agotadas:
      - Fase 1 (PREGATILLO ARMADO): detecta compresion/preparacion (BB acotada o
        base firme, RSI en rango util e impulso inicial positivo) y fija un precio
        de referencia/gatillo.
      - Fase 2 (GATILLO CONFIRMADO): dispara orden solo cuando el precio supera el
        umbral de confirmacion tras el pregatillo.
    """

    def __init__(self, cfg: ConfiguracionV68):
        self.cfg = cfg

    def evaluar(
        self,
        par: str,
        tech: Dict[str, Any],
        pregatillo_previo: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        if not self.cfg.pregatillo_enabled:
            precio_act = a_float(tech.get("precio_cierre"))
            return {
                "par": par,
                "estado": "GATILLO_CONFIRMADO",
                "armado": True,
                "gatillo_disparado": True,
                "precio_ref": precio_act,
                "motivo": "PREGATILLO_BYPASS",
            }

        precio_act = a_float(tech.get("precio_cierre"))
        bb_pct = a_float(tech.get("bb_ancho_pct"), 999.0)
        rsi_val = a_float(tech.get("rsi_14"), 50.0)
        impulso_pct = a_float(tech.get("impulso_vela_pct"), 0.0)

        cond_rsi = self.cfg.rsi_min_pregatillo <= rsi_val <= self.cfg.rsi_max_pregatillo
        cond_compresion = (bb_pct <= self.cfg.bb_ancho_max_pct) or (a_float(tech.get("rango_10_pct")) <= 6.0)
        cond_impulso_base = impulso_pct >= self.cfg.min_impulso_pregatillo_pct

        # Si ya existia un pregatillo armado para el par, comprobar si confirmo gatillo
        if isinstance(pregatillo_previo, dict) and pregatillo_previo.get("estado") == "PREGATILLO_ARMADO":
            precio_ref = a_float(pregatillo_previo.get("precio_ref"), precio_act)
            avance_pct = ((precio_act - precio_ref) / precio_ref * 100.0) if precio_ref > 0 else 0.0
            if avance_pct >= self.cfg.confirmacion_gatillo_pct and cond_rsi:
                return {
                    "par": par,
                    "estado": "GATILLO_CONFIRMADO",
                    "armado": True,
                    "gatillo_disparado": True,
                    "precio_ref": precio_ref,
                    "avance_desde_pregatillo_pct": round(avance_pct, 4),
                    "motivo": f"CONFIRMACION_GATILLO(+{avance_pct:.2f}%)",
                }
            # Si el precio retrocede mas alla del limite de perdida, cancelar pregatillo
            if avance_pct <= self.cfg.max_loss_pct:
                return {
                    "par": par,
                    "estado": "CANCELADO",
                    "armado": False,
                    "gatillo_disparado": False,
                    "precio_ref": precio_ref,
                    "avance_desde_pregatillo_pct": round(avance_pct, 4),
                    "motivo": "INVALIDADO_POR_CAIDA",
                }
            return {
                "par": par,
                "estado": "PREGATILLO_ARMADO",
                "armado": True,
                "gatillo_disparado": False,
                "precio_ref": precio_ref,
                "avance_desde_pregatillo_pct": round(avance_pct, 4),
                "motivo": "ESPERANDO_CONFIRMACION_GATILLO",
            }

        # Evaluacion inicial de armado de pregatillo
        if cond_rsi and (cond_compresion or cond_impulso_base):
            return {
                "par": par,
                "estado": "PREGATILLO_ARMADO",
                "armado": True,
                "gatillo_disparado": False,
                "precio_ref": precio_act,
                "avance_desde_pregatillo_pct": 0.0,
                "motivo": f"ARMADO(RSI={rsi_val:.1f}, BB={bb_pct:.2f}%, Imp={impulso_pct:.2f}%)",
            }

        return {
            "par": par,
            "estado": "EN_ESPERA",
            "armado": False,
            "gatillo_disparado": False,
            "precio_ref": precio_act,
            "avance_desde_pregatillo_pct": 0.0,
            "motivo": "SIN_CONDICIONES_PREGATILLO",
        }


class SistemaRelevoV68:
    """
    MEJORA 3 - SISTEMA DE RELEVO (BETA-6.8-RELEVO):
    Gestiona el relevo de posiciones y estados entre ciclos o modulos:
      - Relevo por ganancia objetivo (pasa posicion a custodia/aseguramiento)
      - Relevo por estancamiento (libera cupo si la posicion no avanza tras N ciclos)
      - Relevo por corte doble / perdida maxima (-0.30% y max 2 stop cuts)
      - Paquete de relevo serializable para auditoria, Telegram y panel web
    """

    def __init__(self, cfg: ConfiguracionV68):
        self.cfg = cfg

    def evaluar_posicion(self, pos: Dict[str, Any], precio_actual: float) -> Dict[str, Any]:
        entrada = a_float(pos.get("precio_entrada"))
        if entrada <= 0 or precio_actual <= 0:
            return {"accion": "HOLD", "pnl_pct": 0.0, "motivo": "PRECIO_INVALIDO"}

        pnl_pct = ((precio_actual - entrada) / entrada) * 100.0
        max_pnl_pct = max(a_float(pos.get("max_pnl_pct"), pnl_pct), pnl_pct)
        ciclos = int(a_float(pos.get("ciclos_abierta"), 0)) + 1
        escudo_armado = bool(pos.get("escudo_breakeven_armado", False))

        # 1. Perdida maxima (-0.30%)
        if pnl_pct <= self.cfg.max_loss_pct:
            return {
                "accion": "RELEVO_CIERRE_STOP",
                "pnl_pct": round(pnl_pct, 4),
                "max_pnl_pct": round(max_pnl_pct, 4),
                "ciclos_abierta": ciclos,
                "escudo_breakeven_armado": escudo_armado,
                "motivo": f"STOP_MAXIMO({pnl_pct:.2f}%<={self.cfg.max_loss_pct:.2f}%)",
            }

        # 2. Activar escudo breakeven (+0.20%)
        if pnl_pct >= self.cfg.breakeven_shield_pct:
            escudo_armado = True

        # 3. Si el escudo breakeven estaba armado y el precio vuelve a caer bajo +0.05%
        if escudo_armado and pnl_pct <= 0.05:
            return {
                "accion": "RELEVO_BREAKEVEN",
                "pnl_pct": round(pnl_pct, 4),
                "max_pnl_pct": round(max_pnl_pct, 4),
                "ciclos_abierta": ciclos,
                "escudo_breakeven_armado": True,
                "motivo": f"DEFENSA_BREAKEVEN({pnl_pct:.2f}%)",
            }

        # 4. Relevo por toma de ganancia / traspaso a custodia
        if pnl_pct >= self.cfg.relevo_min_ganancia_pct and self.cfg.relevo_enabled:
            return {
                "accion": "RELEVO_CUSTODIA_GANANCIA",
                "pnl_pct": round(pnl_pct, 4),
                "max_pnl_pct": round(max_pnl_pct, 4),
                "ciclos_abierta": ciclos,
                "escudo_breakeven_armado": escudo_armado,
                "motivo": f"RELEVO_OBJETIVO(+{pnl_pct:.2f}%)",
            }

        # 5. Relevo por estancamiento para liberar cupo
        if self.cfg.relevo_enabled and ciclos >= self.cfg.relevo_rotar_en_estancamiento_ciclos and pnl_pct < 0.10:
            return {
                "accion": "RELEVO_ROTACION_ESTANCAMIENTO",
                "pnl_pct": round(pnl_pct, 4),
                "max_pnl_pct": round(max_pnl_pct, 4),
                "ciclos_abierta": ciclos,
                "escudo_breakeven_armado": escudo_armado,
                "motivo": f"ROTACION_CICLOS({ciclos}>={self.cfg.relevo_rotar_en_estancamiento_ciclos})",
            }

        return {
            "accion": "HOLD",
            "pnl_pct": round(pnl_pct, 4),
            "max_pnl_pct": round(max_pnl_pct, 4),
            "ciclos_abierta": ciclos,
            "escudo_breakeven_armado": escudo_armado,
            "motivo": "MANTENER_POSICION",
        }

    def construir_paquete_relevo(
        self,
        estado: Dict[str, Any],
        eventos_ciclo: List[Dict[str, Any]],
    ) -> Dict[str, Any]:
        raw_firma = json.dumps({
            "version": VERSION_TAG,
            "stop_cuts": estado.get("stop_cuts_count", 0),
            "posiciones": sorted(list((estado.get("posiciones_activas") or {}).keys())),
            "eventos": [e.get("accion") for e in eventos_ciclo],
        }, sort_keys=True)
        firma_sha256 = hashlib.sha256(raw_firma.encode("utf-8")).hexdigest()[:16]
        return {
            "version": VERSION_TAG,
            "modo": self.cfg.mercado_modo,
            "timestamp_utc": ahora_utc().isoformat(),
            "timestamp_art": ahora_art().isoformat(),
            "firma_relevo": firma_sha256,
            "stop_cuts_count": estado.get("stop_cuts_count", 0),
            "max_stop_cuts": self.cfg.max_stop_cuts,
            "bloqueado_por_corte_doble": bool(estado.get("bloqueado_por_corte_doble", False)),
            "posiciones_activas": estado.get("posiciones_activas", {}),
            "pregatillos_activos": estado.get("pregatillos_activos", {}),
            "eventos_ciclo": eventos_ciclo,
            "dashboard_url": self.cfg.web_dashboard_url,
        }


# ==============================================================================
# 5. NOTIFICADOR TELEGRAM Y EXPORTADOR EXCEL
# ==============================================================================
class NotificadorTelegram:
    def __init__(self, token: str, chat_id: str, topic_id: int, timeout: int = 12, max_retries: int = 3):
        self.token = token
        self.chat_id = chat_id
        self.topic_id = topic_id
        self.timeout = timeout
        self.max_retries = max_retries
        self.session = requests.Session()

    def enviar_html(self, mensaje_html: str) -> bool:
        if not self.token or not self.chat_id:
            logger.info("Telegram omitido (sin TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID configurados).")
            return False
        url = f"https://api.telegram.org/bot{self.token}/sendMessage"
        payload = {
            "chat_id": self.chat_id,
            "message_thread_id": self.topic_id,
            "text": mensaje_html[:4000],
            "parse_mode": "HTML",
            "disable_web_page_preview": True,
        }
        for intento in range(1, self.max_retries + 1):
            try:
                resp = self.session.post(url, json=payload, timeout=self.timeout)
                if resp.status_code == 429:
                    time.sleep(1.5 * intento)
                    continue
                resp.raise_for_status()
                return True
            except Exception as exc:
                logger.warning("Error enviando mensaje Telegram (intento %d): %s", intento, exc)
                time.sleep(0.5 * intento)
        return False


def exportar_excel_auditoria(ruta: str, resumen: Dict[str, Any], filas_analisis: List[Dict[str, Any]]) -> Optional[str]:
    if not HAS_OPENPYXL:
        return None
    try:
        wb = openpyxl.Workbook()
        ws_res = wb.active
        ws_res.title = "RESUMEN_V6_8"
        ws_res.append(["Campo", "Valor"])
        for k, v in resumen.items():
            ws_res.append([str(k), json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else v])

        ws_det = wb.create_sheet("ANALISIS_PARES")
        headers = [
            "Par", "Precio", "Score_Quirurgico", "Aprobado_Quirurgico",
            "Estado_Pregatillo", "Gatillo_Disparado", "RSI_14", "BB_Ancho_%", "Motivos"
        ]
        ws_det.append(headers)
        header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        for col_idx in range(1, len(headers) + 1):
            cell = ws_det.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        for fila in filas_analisis:
            ws_det.append([
                fila.get("par", ""),
                fila.get("precio", 0.0),
                fila.get("score_quirurgico", 0.0),
                fila.get("aprobado_quirurgico", False),
                fila.get("estado_pregatillo", ""),
                fila.get("gatillo_disparado", False),
                fila.get("rsi_14", 0.0),
                fila.get("bb_ancho_pct", 0.0),
                "; ".join(fila.get("motivos", [])),
            ])

        for ws in (ws_res, ws_det):
            for col in ws.columns:
                max_len = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(max_len + 4, 14), 48)

        wb.save(ruta)
        return ruta
    except Exception as exc:
        logger.error("Error exportando Excel %s: %s", ruta, exc)
        return None


# ==============================================================================
# 6. ORQUESTADOR PRINCIPAL TRADER IA AUTONOMO BETA V6.8
# ==============================================================================
class TraderIAAutonomoBetaV68:
    def __init__(self, config: Optional[ConfiguracionV68] = None):
        self.cfg = config or ConfiguracionV68()
        self.mercado = ClienteMercadoSpot()
        self.quirurgico = MotorQuirurgicoV68(self.cfg)
        self.pregatillo = MotorPregatilloV68(self.cfg)
        self.relevo = SistemaRelevoV68(self.cfg)
        self.telegram = NotificadorTelegram(TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID, TELEGRAM_TOPIC_ID)
        self.estado = self._cargar_estado()

    def _estado_inicial(self) -> Dict[str, Any]:
        return {
            "version": VERSION_TAG,
            "modo": self.cfg.mercado_modo,
            "stop_cuts_count": 0,
            "bloqueado_por_corte_doble": False,
            "posiciones_activas": {},
            "pregatillos_activos": {},
            "ultimo_relevo": {},
            "actualizado_utc": ahora_utc().isoformat(),
        }

    def _cargar_estado(self) -> Dict[str, Any]:
        st = cargar_json_seguro(ESTADO_FILE, self._estado_inicial())
        st.setdefault("stop_cuts_count", 0)
        st.setdefault("bloqueado_por_corte_doble", False)
        st.setdefault("posiciones_activas", {})
        st.setdefault("pregatillos_activos", {})
        st.setdefault("ultimo_relevo", {})
        st["version"] = VERSION_TAG
        st["modo"] = self.cfg.mercado_modo
        return st

    def reset_corte_doble(self) -> None:
        self.estado["stop_cuts_count"] = 0
        self.estado["bloqueado_por_corte_doble"] = False
        self.estado["actualizado_utc"] = ahora_utc().isoformat()
        escribir_json_atomico(ESTADO_FILE, self.estado)
        logger.info("Contador de cortes de stop reiniciado manualmente.")

    def _registrar_historial(self, evento: Dict[str, Any]) -> None:
        hist = cargar_json_seguro(HISTORIAL_FILE, {"eventos": []})
        eventos = hist.get("eventos") if isinstance(hist.get("eventos"), list) else []
        eventos.append(evento)
        hist["eventos"] = eventos[-500:]
        hist["actualizado_utc"] = ahora_utc().isoformat()
        escribir_json_atomico(HISTORIAL_FILE, hist)

    def ejecutar_ciclo(self, pares: List[str], notificar_telegram: bool = False) -> Dict[str, Any]:
        logger.info("Iniciando ciclo %s sobre %d pares (%s)", VERSION_TAG, len(pares), self.cfg.mercado_modo)
        eventos_ciclo: List[Dict[str, Any]] = []
        filas_analisis: List[Dict[str, Any]] = []

        # 1. Seguimiento y relevo de posiciones activas
        posiciones_activas: Dict[str, Any] = dict(self.estado.get("posiciones_activas") or {})
        for par in list(posiciones_activas.keys()):
            pos = posiciones_activas[par]
            ticker, _ = self.mercado.obtener_ticker_24h(par)
            precio_act = a_float(ticker.get("lastPrice")) if ticker else a_float(pos.get("precio_entrada"))
            res_rev = self.relevo.evaluar_posicion(pos, precio_act)
            accion = res_rev["accion"]

            if accion in {"RELEVO_CIERRE_STOP", "RELEVO_BREAKEVEN", "RELEVO_CUSTODIA_GANANCIA", "RELEVO_ROTACION_ESTANCAMIENTO"}:
                pos_cerrada = posiciones_activas.pop(par)
                pos_cerrada["precio_salida"] = precio_act
                pos_cerrada["pnl_pct"] = res_rev["pnl_pct"]
                pos_cerrada["motivo_cierre"] = res_rev["motivo"]
                pos_cerrada["cerrada_utc"] = ahora_utc().isoformat()

                if accion == "RELEVO_CIERRE_STOP":
                    self.estado["stop_cuts_count"] = int(self.estado.get("stop_cuts_count", 0)) + 1
                    if self.estado["stop_cuts_count"] >= self.cfg.max_stop_cuts:
                        self.estado["bloqueado_por_corte_doble"] = True

                ev = {
                    "tipo": "RELEVO_POSICION",
                    "accion": accion,
                    "par": par,
                    "pnl_pct": res_rev["pnl_pct"],
                    "motivo": res_rev["motivo"],
                    "timestamp_utc": ahora_utc().isoformat(),
                }
                eventos_ciclo.append(ev)
                self._registrar_historial({**ev, "detalle": pos_cerrada})
            else:
                pos["max_pnl_pct"] = res_rev["max_pnl_pct"]
                pos["ciclos_abierta"] = res_rev["ciclos_abierta"]
                pos["escudo_breakeven_armado"] = res_rev["escudo_breakeven_armado"]
                pos["ultimo_precio"] = precio_act
                posiciones_activas[par] = pos

        self.estado["posiciones_activas"] = posiciones_activas

        # 2. Escaneo QUIRURGICO + PREGATILLO en pares candidatos
        pregatillos: Dict[str, Any] = dict(self.estado.get("pregatillos_activos") or {})
        bloqueado = bool(self.estado.get("bloqueado_por_corte_doble", False))

        for raw_par in pares:
            par = normalizar_par(raw_par)
            if not par:
                continue

            ticker, fuente_t = self.mercado.obtener_ticker_24h(par)
            velas, fuente_k = self.mercado.obtener_klines(par, interval="5m", limit=105)
            tech = IndicadoresTecnicos.evaluar_serie(velas, requerir_cerrada=self.cfg.requerir_vela_cerrada)

            aud_q = self.quirurgico.auditar_candidato(par, ticker or {}, tech)
            prev_preg = pregatillos.get(par)
            res_preg = self.pregatillo.evaluar(par, tech, prev_preg)

            if res_preg["estado"] == "PREGATILLO_ARMADO":
                pregatillos[par] = {
                    "estado": "PREGATILLO_ARMADO",
                    "precio_ref": res_preg["precio_ref"],
                    "armado_utc": prev_preg.get("armado_utc") if isinstance(prev_preg, dict) and prev_preg.get("armado_utc") else ahora_utc().isoformat(),
                    "fuente": fuente_k or fuente_t or "sin_fuente",
                }
            elif res_preg["estado"] in {"CANCELADO", "GATILLO_CONFIRMADO"}:
                pregatillos.pop(par, None)

            # Si pasa filtro QUIRURGICO y GATILLO CONFIRMADO, y hay cupo y no esta bloqueado por corte doble:
            if (
                not bloqueado
                and aud_q["aprobado_quirurgico"]
                and res_preg["gatillo_disparado"]
                and par not in posiciones_activas
                and len(posiciones_activas) < self.cfg.max_posiciones_activas
                and aud_q["precio"] > 0
            ):
                nueva_pos = {
                    "par": par,
                    "modo": self.cfg.mercado_modo,
                    "precio_entrada": aud_q["precio"],
                    "ultimo_precio": aud_q["precio"],
                    "max_pnl_pct": 0.0,
                    "ciclos_abierta": 0,
                    "escudo_breakeven_armado": False,
                    "score_quirurgico": aud_q["score_quirurgico"],
                    "motivo_entrada": f"QUIRURGICO({aud_q['score_quirurgico']}) + {res_preg['motivo']}",
                    "abierta_utc": ahora_utc().isoformat(),
                }
                posiciones_activas[par] = nueva_pos
                ev_ent = {
                    "tipo": "ENTRADA_SPOT",
                    "accion": "ABRIR_POSICION_SPOT",
                    "par": par,
                    "precio_entrada": aud_q["precio"],
                    "score_quirurgico": aud_q["score_quirurgico"],
                    "motivo": nueva_pos["motivo_entrada"],
                    "timestamp_utc": ahora_utc().isoformat(),
                }
                eventos_ciclo.append(ev_ent)
                self._registrar_historial(ev_ent)

            filas_analisis.append({
                "par": par,
                "precio": aud_q["precio"],
                "score_quirurgico": aud_q["score_quirurgico"],
                "aprobado_quirurgico": aud_q["aprobado_quirurgico"],
                "estado_pregatillo": res_preg["estado"],
                "gatillo_disparado": res_preg["gatillo_disparado"],
                "rsi_14": round(a_float(tech.get("rsi_14"), 50.0), 2),
                "bb_ancho_pct": round(a_float(tech.get("bb_ancho_pct"), 0.0), 2),
                "motivos": aud_q["motivos_rechazo"] + [res_preg["motivo"]],
            })

        self.estado["posiciones_activas"] = posiciones_activas
        self.estado["pregatillos_activos"] = pregatillos
        paquete_relevo = self.relevo.construir_paquete_relevo(self.estado, eventos_ciclo)
        self.estado["ultimo_relevo"] = paquete_relevo
        self.estado["actualizado_utc"] = ahora_utc().isoformat()

        escribir_json_atomico(ESTADO_FILE, self.estado)

        resumen = {
            "version": VERSION_TAG,
            "modo": self.cfg.mercado_modo,
            "timestamp_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
            "pares_evaluados": len(filas_analisis),
            "posiciones_activas": len(posiciones_activas),
            "pregatillos_armados": len(pregatillos),
            "stop_cuts_count": self.estado["stop_cuts_count"],
            "bloqueado_por_corte_doble": self.estado["bloqueado_por_corte_doble"],
            "eventos_en_ciclo": len(eventos_ciclo),
            "firma_relevo": paquete_relevo["firma_relevo"],
            "errores_red": self.mercado.errores_red[-5:],
        }

        exportar_excel_auditoria(EXCEL_REPORTE_FILE, resumen, filas_analisis)

        if notificar_telegram:
            msg = (
                f"<b>{html.escape(VERSION_TAG)}</b> ({html.escape(self.cfg.mercado_modo)})\n"
                f"• Pares auditados: <b>{len(filas_analisis)}</b> | Pregatillos: <b>{len(pregatillos)}</b>\n"
                f"• Posiciones activas: <b>{len(posiciones_activas)}/{self.cfg.max_posiciones_activas}</b>\n"
                f"• Stop cuts: <b>{self.estado['stop_cuts_count']}/{self.cfg.max_stop_cuts}</b> "
                f"(Bloqueo: <b>{self.estado['bloqueado_por_corte_doble']}</b>)\n"
                f"• Firma relevo: <code>{html.escape(paquete_relevo['firma_relevo'])}</code>"
            )
            self.telegram.enviar_html(msg)

        return {
            "resumen": resumen,
            "paquete_relevo": paquete_relevo,
            "analisis": filas_analisis,
        }


def main() -> None:
    pares_defecto = [
        s.strip()
        for s in (os.getenv("TRADER_IA_PARES") or "BTCUSDT,ETHUSDT,SOLUSDT,BNBUSDT").split(",")
        if s.strip()
    ]
    notificar = (os.getenv("NOTIFICAR_TELEGRAM") or "0").strip() in {"1", "true", "TRUE", "yes"}
    bot = TraderIAAutonomoBetaV68()
    resultado = bot.ejecutar_ciclo(pares_defecto, notificar_telegram=notificar)
    print(json.dumps(resultado["resumen"], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
