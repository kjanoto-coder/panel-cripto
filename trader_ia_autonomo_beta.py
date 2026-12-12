#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO • V6.9-ESPEJO-VIVO-CADENA-UNIFICADA
Cadena en vivo sincronizada de punta a punta:
  PRE-EXPLOSIÓN (Excel/JSON) ──▶ MATRIZ CENTRAL (Excel/JSON) ──▶ TRADER IA AUTÓNOMO (Excel/JSON/Telegram)

Mejoras clave V6.9:
1. Lee en vivo los Excels y JSONs de Matriz Central y Pre-Explosión (detectando cambios por mtime y contenido)
   para que cualquier cambio en Pre-Explosión o Matriz Central se refleje automáticamente en el Excel y reporte del Trader IA.
2. Opera en vivo de forma continua (sin corte a los 2 min por defecto; configurable vía DURACION_RAPIDA_SEGUNDOS).
3. Sincroniza 3_MESA_LIMPIA_JEFE y Cola Cupo (#1, #2, #3) con las monedas vigentes de Matriz Central y Pre-Explosión,
   mostrando en qué eslabones de la cadena aparece cada moneda (PRE-EXP + MATRIZ + 5M).
4. Aplica perfil BALANCEADO sobre velas 5m de Binance (Alineación >= 2/4, Vol Surge 5m >= 1.5x, RSI 5m <= 78),
   sin techo de subida, salida al retroceder -0.30% desde el pico y pérdida máxima <= 1.0%.
5. Genera Excel de 8 pestañas con fórmulas dinámicas, totales y formato limpio, más reporte HTML en Telegram.
"""

import os
import re
import sys
import json
import glob
import time
import uuid
import math
import html
import hashlib
import subprocess
from dataclasses import dataclass, field
from datetime import datetime, timezone, timedelta

for mod, pkg in [("requests", "requests"), ("openpyxl", "openpyxl"), ("pandas", "pandas")]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TZ_ART = timezone(timedelta(hours=-3))
VERSION_BOT = "V6.9-ESPEJO-VIVO-CADENA-UNIFICADA"

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX",
}

BINANCE_BASE_URLS = [
    "https://api.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://data-api.binance.vision",
]


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def semana_iso_art(dt: datetime = None) -> str:
    d = dt or ahora_art()
    iso_y, iso_w, _ = d.isocalendar()
    return f"{iso_y}-W{iso_w:02d}"


def a_float(val, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else float(default)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return float(default)
    try:
        f = float(m.group(0))
        return f if math.isfinite(f) else float(default)
    except Exception:
        return float(default)


def a_bool(val, default: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    if isinstance(val, str):
        s = val.strip().lower()
        if s in {"1", "true", "yes", "si", "sí", "ok", "activo", "activa"}:
            return True
        if s in {"0", "false", "no", "inactivo", "inactiva"}:
            return False
    return default


def fmt_precio(p: float) -> str:
    v = a_float(p, 0.0)
    if v <= 0:
        return "$0.00"
    if v >= 100:
        return f"${v:,.2f}"
    if v >= 1:
        return f"${v:,.4f}"
    if v >= 0.01:
        return f"${v:.5f}"
    return f"${v:.8f}".rstrip("0").rstrip(".")


def normalizar_ticker(raw) -> str:
    if not raw:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    if not s or s in EXCL_BASE or s.isdigit() or not re.match(r"^[A-Z0-9]+$", s):
        return ""
    return s


def _parsear_topic_id(raw: str) -> int:
    s = str(raw or "").strip()
    if not s:
        return 0
    try:
        return int(s)
    except ValueError:
        return 0


def buscar_archivo_mas_reciente(patron_o_nombre: str) -> str:
    if not patron_o_nombre:
        return ""
    candidatos = []
    if os.path.isfile(patron_o_nombre):
        candidatos.append(patron_o_nombre)
    base, ext = os.path.splitext(os.path.basename(patron_o_nombre))
    patrones = [
        patron_o_nombre,
        f"**/{patron_o_nombre}",
        f"**/{base}*{ext}" if ext else f"**/{base}*",
    ]
    for pat in patrones:
        for p in glob.glob(pat, recursive=True):
            if os.path.isfile(p) and not os.path.basename(p).startswith("~$") and ".tmp" not in os.path.basename(p):
                candidatos.append(p)
    if not candidatos:
        return ""
    unicos = list(dict.fromkeys(os.path.abspath(c) for c in candidatos))
    unicos.sort(key=lambda p: -os.path.getmtime(p))
    return unicos[0]


@dataclass
class ConfiguracionV69:
    archivo_salida_trader: str = field(default_factory=lambda: (os.getenv("ARCHIVO_SALIDA_TRADER") or "estado_trader_ia_autonomo.json").strip())
    archivo_reporte_txt: str = field(default_factory=lambda: (os.getenv("ARCHIVO_REPORTE_TXT") or "reporte_trader_ia_autonomo.txt").strip())
    archivo_excel_registro: str = field(default_factory=lambda: (os.getenv("ARCHIVO_EXCEL_REGISTRO") or os.getenv("ARCHIVO_EXCEL_TRADER") or "registro_trader_ia_autonomo.xlsx").strip())

    matriz_central_fuentes: list = field(default_factory=lambda: [
        p.strip() for p in (
            os.getenv("MATRIZ_CENTRAL_FUENTES")
            or "MATRIZ_CENTRAL_MAESTRA.xlsx,estado_matriz_central.json,cerebro_matriz_central.json,pase_trader_ia.json"
        ).split(",") if p.strip()
    ])
    pre_explosion_fuentes: list = field(default_factory=lambda: [
        p.strip() for p in (
            os.getenv("PRE_EXPLOSION_FUENTES")
            or "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v3.xlsx,reporte_ia_pre_explosion.json,estado_pre_explosion.json"
        ).split(",") if p.strip()
    ])

    # Perfil Balanceado + 4 estados del gráfico en 5m
    perfil_disparo: str = "BALANCEADO"
    min_alineacion_5m: int = field(default_factory=lambda: int(float(os.getenv("MIN_ALINEACION_5M") or 2)))
    min_vol_surge_5m: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_SURGE_5M") or 1.50))
    rsi_max_ignicion_5m: float = field(default_factory=lambda: float(os.getenv("RSI_MAX_IGNICION_5M") or 78.0))
    rsi_min_ignicion_5m: float = field(default_factory=lambda: float(os.getenv("RSI_MIN_IGNICION_5M") or 42.0))
    bb_width_compresion_max_pct: float = field(default_factory=lambda: float(os.getenv("BB_WIDTH_COMPRESION_MAX_PCT") or 3.5))
    max_extension_desde_base_5m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_EXTENSION_DESDE_BASE_5M_PCT") or 5.0))
    techo_cambio_24h_entrada_pct: float = field(default_factory=lambda: float(os.getenv("TECHO_CAMBIO_24H_ENTRADA_PCT") or 18.0))

    # Riesgo y salida exacta (Sin techo subida | Salida -0.30% desde pico | Pérdida máx <= 1.0%)
    stop_perdida_max_pct: float = field(default_factory=lambda: min(1.0, max(0.1, float(os.getenv("STOP_PERDIDA_MAX_PCT") or 1.0))))
    activacion_tolerancia_cero_pct: float = field(default_factory=lambda: float(os.getenv("ACTIVACION_TOLERANCIA_CERO_PCT") or 0.35))
    blindaje_piso_real_pct: float = field(default_factory=lambda: float(os.getenv("BLINDAJE_PISO_REAL_PCT") or 0.15))
    retroceso_pico_salida_pct: float = field(default_factory=lambda: float(os.getenv("RETROCESO_PICO_SALIDA_PCT") or 0.30))

    # Cola por cupo y anti-corte
    cola_monedas_por_cupo: int = 3
    max_cortes_veto_moneda: int = field(default_factory=lambda: int(float(os.getenv("MAX_CORTES_VETO_MONEDA") or 2)))
    enfriamiento_corte_min: float = field(default_factory=lambda: float(os.getenv("ENFRIAMIENTO_CORTE_MIN") or 30.0))

    # Capital, ritmo y Telegram
    capital_base_usd: float = field(default_factory=lambda: float(os.getenv("CAPITAL_BASE_USD") or 3500.0))
    traders_por_grupo: int = 3
    meta_semanal_usd: float = field(default_factory=lambda: float(os.getenv("META_SEMANAL_USD") or 600.0))
    poll_vivo_segundos: float = field(default_factory=lambda: max(2.0, float(os.getenv("POLL_VIVO_SEGUNDOS") or os.getenv("SEGUNDOS_POLL_VIVO") or 5.0)))
    operacion_continua_sin_parar_en_meta: bool = field(default_factory=lambda: a_bool(os.getenv("OPERACION_CONTINUA_SIN_PARAR_EN_META"), True))

    telegram_bot_token: str = field(default_factory=lambda: (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN_TRADER") or "").strip())
    telegram_chat_id: str = field(default_factory=lambda: (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("TELEGRAM_CHAT_ID_TRADER") or "").strip())
    telegram_topic_id: int = field(default_factory=lambda: _parsear_topic_id(os.getenv("TELEGRAM_TOPIC_ID") or ""))
    enviar_telegram_cada_ciclo: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_TELEGRAM_CADA_CICLO"), False))
    enviar_excel_telegram: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_EXCEL_TELEGRAM"), True))

    @property
    def asignacion_usd_default(self) -> float:
        return round(self.capital_base_usd / max(1, self.traders_por_grupo), 2)


def _request_json_con_reintento(session: requests.Session, url: str, params: dict = None, timeout: float = 8.0):
    backoffs = [0.5, 1.0, 1.5]
    for intento, espera in enumerate(backoffs):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                data = r.json()
                if data is not None:
                    if isinstance(data, list) and any(not isinstance(x, (dict, list)) for x in data):
                        continue
                    return data
        except Exception:
            pass
        if intento < len(backoffs) - 1:
            time.sleep(espera)
    return None


def _ema_serie(valores: list, periodo: int) -> list:
    if not valores:
        return []
    k = 2.0 / (periodo + 1.0)
    emas = [valores[0]]
    for v in valores[1:]:
        emas.append(v * k + emas[-1] * (1.0 - k))
    return emas


def _rsi_ultimo(cierres: list, periodo: int = 14) -> float:
    if len(cierres) < periodo + 1:
        return 50.0
    ganancias = []
    perdidas = []
    for i in range(1, len(cierres)):
        diff = cierres[i] - cierres[i - 1]
        ganancias.append(max(0.0, diff))
        perdidas.append(max(0.0, -diff))
    avg_g = sum(ganancias[:periodo]) / periodo
    avg_p = sum(perdidas[:periodo]) / periodo
    for i in range(periodo, len(ganancias)):
        avg_g = (avg_g * (periodo - 1) + ganancias[i]) / periodo
        avg_p = (avg_p * (periodo - 1) + perdidas[i]) / periodo
    if avg_p == 0:
        return 100.0 if avg_g > 0 else 50.0
    rs = avg_g / avg_p
    return round(100.0 - (100.0 / (1.0 + rs)), 2)


def _calcular_alineacion_5m_desde_klines(klines: list, cfg: ConfiguracionV69) -> dict:
    if not isinstance(klines, list) or len(klines) < 30:
        return {
            "estado_grafico": "COMPRESION",
            "alineacion_score": 0,
            "alineacion_txt": "0/4",
            "vol_surge_5m": 1.0,
            "taker_buy_pct": 50.0,
            "rsi_5m": 50.0,
            "bb_width_5m_pct": 0.0,
            "extension_base_pct": 0.0,
            "disparo_balanceado_ok": False,
            "detalle": "Velas 5m insuficientes; armada en espera.",
        }

    opens = [a_float(k[1]) for k in klines]
    highs = [a_float(k[2]) for k in klines]
    lows = [a_float(k[3]) for k in klines]
    closes = [a_float(k[4]) for k in klines]
    vols = [a_float(k[5]) for k in klines]
    taker_vols = [a_float(k[9]) for k in klines]

    c_act = closes[-1]
    o_act = opens[-1]
    h_act = highs[-1]
    l_act = lows[-1]

    ema7 = _ema_serie(closes, 7)[-1]
    ema25 = _ema_serie(closes, 25)[-1]
    ema99 = _ema_serie(closes, min(99, len(closes)))[-1]

    ema12 = _ema_serie(closes, 12)
    ema26 = _ema_serie(closes, 26)
    macd_line = [a - b for a, b in zip(ema12, ema26)]
    sig_line = _ema_serie(macd_line, 9)
    macd_hist = macd_line[-1] - sig_line[-1]

    rsi_5m = _rsi_ultimo(closes, 14)

    ventana_bb = closes[-20:]
    media_bb = sum(ventana_bb) / 20.0
    var_bb = sum((x - media_bb) ** 2 for x in ventana_bb) / 20.0
    std_bb = math.sqrt(var_bb)
    bb_width_pct = round(((4.0 * std_bb) / media_bb) * 100.0, 3) if media_bb > 0 else 0.0

    vol_base = sum(vols[-21:-1]) / 20.0 if len(vols) >= 21 else (sum(vols[:-1]) / max(1, len(vols) - 1))
    vol_surge = round(vols[-1] / vol_base, 2) if vol_base > 0 else 1.0
    taker_buy_pct = round((taker_vols[-1] / vols[-1]) * 100.0, 1) if vols[-1] > 0 else 50.0

    min_base_1h = min(lows[-12:]) if len(lows) >= 12 else min(lows)
    max_prev_6 = max(highs[-7:-1]) if len(highs) >= 7 else max(highs[:-1])
    extension_pct = round(((c_act - min_base_1h) / min_base_1h) * 100.0, 2) if min_base_1h > 0 else 0.0

    c1_ema = c_act > ema7 and ema7 >= ema25
    c2_macd = macd_hist > 0 and macd_line[-1] >= macd_line[-2]
    c3_ruptura = c_act >= max_prev_6 or (c_act > o_act and c_act > ema99)
    c4_flujo = vol_surge >= cfg.min_vol_surge_5m and taker_buy_pct >= 50.0
    score_4 = int(c1_ema) + int(c2_macd) + int(c3_ruptura) + int(c4_flujo)

    rango_vela = max(1e-12, h_act - l_act)
    mecha_sup_ratio = (h_act - max(o_act, c_act)) / rango_vela
    es_rechazo = (c_act < o_act and mecha_sup_ratio > 0.68) or (mecha_sup_ratio > 0.80 and vol_surge >= 2.0)

    if es_rechazo:
        estado = "RUIDO_O_CORTE"
    elif extension_pct > cfg.max_extension_desde_base_5m_pct or rsi_5m > cfg.rsi_max_ignicion_5m:
        estado = "EXTENDIDA"
    elif (
        score_4 >= cfg.min_alineacion_5m
        and vol_surge >= cfg.min_vol_surge_5m
        and cfg.rsi_min_ignicion_5m <= rsi_5m <= cfg.rsi_max_ignicion_5m
        and c_act >= o_act
    ):
        estado = "IGNICION_TEMPRANA"
    else:
        estado = "COMPRESION"

    disparo_ok = (estado == "IGNICION_TEMPRANA")
    return {
        "estado_grafico": estado,
        "alineacion_score": score_4,
        "alineacion_txt": f"{score_4}/4",
        "vol_surge_5m": vol_surge,
        "taker_buy_pct": taker_buy_pct,
        "rsi_5m": rsi_5m,
        "bb_width_5m_pct": bb_width_pct,
        "extension_base_pct": extension_pct,
        "disparo_balanceado_ok": disparo_ok,
        "detalle": (
            f"[{estado}] Alin={score_4}/4 | Vol5m={vol_surge:.2f}x | "
            f"Taker={taker_buy_pct:.0f}% | RSI={rsi_5m:.1f} | Ext={extension_pct:+.2f}%"
        ),
    }


def _leer_tabla_excel_limpia(ruta_xlsx: str, hoja: str) -> list:
    try:
        raw = pd.read_excel(ruta_xlsx, sheet_name=hoja, header=None)
        if raw is None or raw.empty:
            return []
        header_row = None
        for idx in range(min(6, len(raw))):
            row_vals = [str(x).strip() for x in raw.iloc[idx].tolist() if pd.notna(x) and str(x).strip()]
            joined = " ".join(row_vals).lower()
            if any(k in joined for k in ("moneda", "ticker", "rank", "estado", "id orden")):
                header_row = idx
                break
        if header_row is None:
            return []
        cols = [str(x).strip() if pd.notna(x) and str(x).strip() else f"col_{i}" for i, x in enumerate(raw.iloc[header_row].tolist())]
        body = raw.iloc[header_row + 1 :].copy()
        body.columns = cols
        registros = []
        for _, r in body.iterrows():
            d = {}
            tiene_dato = False
            for c in cols:
                v = r[c]
                if pd.notna(v) and str(v).strip() != "":
                    d[c] = v
                    tiene_dato = True
            if tiene_dato:
                registros.append(d)
        return registros
    except Exception:
        return []


def _parsear_excel_matriz_central(ruta_xlsx: str) -> dict:
    etapa1 = _leer_tabla_excel_limpia(ruta_xlsx, "1_ETAPA1_CAZADOR_10A5")
    etapa3 = _leer_tabla_excel_limpia(ruta_xlsx, "3_ETAPA3_TRADER_VERDES_DIAS")
    etapa4 = _leer_tabla_excel_limpia(ruta_xlsx, "4_ETAPA4_ROJAS_PREGATILLO")

    ordenes = []
    for row in etapa4:
        tk = normalizar_ticker(row.get("Moneda") or row.get("Ticker"))
        if not tk:
            continue
        ordenes.append({
            "ticker": tk,
            "carril": "ROJO",
            "estado_orden": "PRE_GATILLO",
            "prioridad": a_float(row.get("Score %") or row.get("Score"), 80.0),
            "accion": str(row.get("Modo Entrada") or "ESPERAR CRUCE 5M"),
            "senales": f"{row.get('Prioridad Compra') or ''} | Alin5m={row.get('Alineación 5m') or ''} | BB1H={row.get('BB 1H') or ''}",
            "precio_entrada": a_float(row.get("Entrada ($)") or row.get("Precio Actual ($)"), 0.0),
            "stop_loss": a_float(row.get("SL (-3.5%)") or row.get("Limit2 ($)"), 0.0),
            "comprimida": True,
            "en_pre_gatillo": True,
        })

    verdes = []
    for row in etapa3:
        tk = normalizar_ticker(row.get("Moneda") or row.get("Ticker"))
        if not tk:
            continue
        verdes.append({
            "ticker": tk,
            "carril": "VERDE",
            "estado_orden": "SOPORTE_VERDE",
            "prioridad": 82.0,
            "accion": str(row.get("Acción") or "COMPRA_SOPORTE_DIAS"),
            "senales": str(row.get("Motivo Técnico") or row.get("Horizonte") or "SOPORTE_VERDE"),
            "precio_entrada": a_float(row.get("Entrada ($)"), 0.0),
            "stop_loss": a_float(row.get("Stop Loss (-4.2%)"), 0.0),
            "comprimida": True,
            "en_pre_gatillo": True,
        })

    for row in etapa1:
        tk = normalizar_ticker(row.get("Moneda") or row.get("Ticker"))
        if not tk:
            continue
        etiqueta = str(row.get("Etiqueta Embudo") or "")
        if "TOP 5" in etiqueta.upper() or "COMPRES" in str(row.get("Estructura 1D") or "").upper():
            ordenes.append({
                "ticker": tk,
                "carril": "ROJO",
                "estado_orden": "TOP5_E1",
                "prioridad": a_float(row.get("Blindaje %"), 85.0),
                "accion": "ESCALADA_E1_A_PREEXP",
                "senales": f"{etiqueta} | {row.get('Estructura 1D') or ''}",
                "precio_entrada": a_float(row.get("Precio Actual ($)"), 0.0),
                "comprimida": True,
                "en_pre_gatillo": True,
            })

    return {
        "origen_tipo": "EXCEL_MATRIZ",
        "ordenes_ejecutables": ordenes,
        "etapa_3_mesa_trader_verdes": verdes,
    }


def _parsear_excel_pre_explosion(ruta_xlsx: str) -> dict:
    hoja0 = _leer_tabla_excel_limpia(ruta_xlsx, "0_TOP_OPERATIVO_MATRIZ")
    hoja17 = _leer_tabla_excel_limpia(ruta_xlsx, "17_PRE_GATILLO_5M_ROJAS")
    hoja2 = _leer_tabla_excel_limpia(ruta_xlsx, "2_CANDIDATAS_PRE_EXPLOSION")

    top_pot = []
    vistos = set()

    for row in hoja17:
        tk = normalizar_ticker(row.get("Moneda") or row.get("Ticker"))
        if not tk or tk in vistos:
            continue
        vistos.add(tk)
        est_5m = str(row.get("Estado Pre-Gatillo 5m") or "")
        alin_5m = str(row.get("Alineación 5m") or "")
        vol_5m = a_float(row.get("Vol Surge 5m"), 1.0)
        bb_1h = a_float(row.get("BB Width 1h %"), 99.0)
        score_base = 92.0 if "IGNICI" in est_5m.upper() else (86.0 if "PRE-GATILLO" in est_5m.upper() else 78.0)
        top_pot.append({
            "ticker": tk,
            "carril": "ROJO",
            "estado": est_5m or "PRE_GATILLO_5M",
            "senales": f"5m={est_5m} | Alin={alin_5m} | Vol5m={vol_5m:.2f}x | BB1H={bb_1h:.2f}%",
            "score": score_base,
            "precio_ref": a_float(row.get("Precio Actual"), 0.0),
            "soporte": a_float(row.get("Stop Loss"), 0.0),
            "en_pre_gatillo": True,
            "comprimida": True,
        })

    for row in hoja0:
        tk = normalizar_ticker(row.get("Moneda") or row.get("Ticker"))
        if not tk or tk in vistos:
            continue
        vistos.add(tk)
        top_pot.append({
            "ticker": tk,
            "carril": "ROJO",
            "estado": str(row.get("Estado Embudo") or "TOP_10_POTENCIAL"),
            "senales": f"{row.get('Señal Gatillo 15m (MA+MACD)') or ''} | {row.get('Estructura 1D') or ''}",
            "score": a_float(row.get("Precisión (%)"), 85.0),
            "precio_ref": a_float(row.get("Precio Entrada ($)"), 0.0),
            "soporte": a_float(row.get("Stop Sugerido (-3.5%)"), 0.0),
            "en_pre_gatillo": True,
            "comprimida": True,
        })

    for row in hoja2[:25]:
        tk = normalizar_ticker(row.get("Moneda") or row.get("Ticker"))
        if not tk or tk in vistos:
            continue
        apta = str(row.get("Apta") or "").strip().upper()
        if apta in {"SÍ", "SI", "TRUE", "1"}:
            vistos.add(tk)
            top_pot.append({
                "ticker": tk,
                "carril": "ROJO",
                "estado": str(row.get("Estructura 1D") or "CANDIDATA_PRE_EXPLOSION"),
                "senales": f"Gatillo15m={row.get('Gatillo 15m') or ''} | OB={row.get('OB Ratio') or ''}",
                "score": a_float(row.get("Score"), 80.0),
                "precio_ref": a_float(row.get("Precio Actual"), 0.0),
                "soporte": a_float(row.get("SL Prec"), 0.0),
                "en_pre_gatillo": str(row.get("Gatillo 15m") or "").upper() in {"SÍ", "SI", "TRUE"},
                "comprimida": True,
            })

    return {
        "origen_tipo": "EXCEL_PRE_EXPLOSION",
        "top_10_potencial": top_pot[:20],
    }


def cargar_fuente_en_vivo(fuentes: list, session: requests.Session, rol: str) -> tuple:
    mejor_ruta = ""
    mejor_mtime = -1.0
    for f in fuentes:
        if not f or f.startswith(("http://", "https://")):
            continue
        ruta = buscar_archivo_mas_reciente(f)
        if ruta and os.path.isfile(ruta):
            mt = os.path.getmtime(ruta)
            if mt > mejor_mtime:
                mejor_mtime = mt
                mejor_ruta = ruta

    if mejor_ruta:
        ext = os.path.splitext(mejor_ruta)[1].lower()
        if ext in {".xlsx", ".xls"}:
            datos = _parsear_excel_matriz_central(mejor_ruta) if rol == "MATRIZ" else _parsear_excel_pre_explosion(mejor_ruta)
            stamp = datetime.fromtimestamp(mejor_mtime, TZ_ART).strftime("%H:%M:%S")
            return datos, f"{os.path.basename(mejor_ruta)} ({stamp} ART)"
        try:
            with open(mejor_ruta, "r", encoding="utf-8") as fp:
                datos = json.load(fp)
            if isinstance(datos, dict) and datos:
                stamp = datetime.fromtimestamp(mejor_mtime, TZ_ART).strftime("%H:%M:%S")
                return datos, f"{os.path.basename(mejor_ruta)} ({stamp} ART)"
        except Exception:
            pass

    for fuente in fuentes:
        if fuente and fuente.startswith(("http://", "https://")):
            data = _request_json_con_reintento(session, fuente, timeout=6.0)
            if isinstance(data, dict) and data:
                return data, fuente

    return {}, "NO_DISPONIBLE"


def _es_pre_gatillo(item: dict, forzar_pre: bool = False) -> bool:
    if forzar_pre:
        return True
    for k in ("en_pre_gatillo", "pre_gatillo", "pregatillo", "gatillo_listo"):
        if k in item and a_bool(item.get(k), False):
            return True
    texto = " ".join(
        str(item.get(c) or "")
        for c in ("carril", "estado", "estado_orden", "senales", "motivo", "origen", "etapa", "fase", "bb_1h", "accion")
    ).lower()
    return any(tok in texto for tok in ("pre_gatillo", "pre-gatillo", "pregatillo", "cruce 5m", "ignici", "soporte"))


def _es_comprimida(item: dict) -> bool:
    for k in ("comprimida", "en_compresion", "compresion_activa", "squeeze"):
        if k in item and a_bool(item.get(k), False):
            return True
    texto = " ".join(
        str(item.get(c) or "")
        for c in ("estado", "senales", "motivo", "bb_1h", "bb_5m", "compresion", "estructura", "accion")
    ).lower()
    if any(tok in texto for tok in ("comprim", "squeeze", "estrech", "caja", "nudo", "soporte")):
        return True
    ancho_bb = a_float(item.get("bb_width_pct") or item.get("ancho_bb_pct") or item.get("bb_ancho"), -1.0)
    return 0.0 < ancho_bb <= 4.5


def recopilar_cadena_espejo(datos_matriz: dict, datos_preexp: dict, cfg: ConfiguracionV69) -> dict:
    rojas_map = {}
    verdes_map = {}
    orden_rojas = []
    orden_verdes = []

    def _upsert(item: dict, rama_default: str, origen_tag: str, forzar_pre: bool = False):
        if not isinstance(item, dict):
            return
        tk = normalizar_ticker(item.get("ticker") or item.get("symbol") or item.get("moneda"))
        if not tk:
            return
        pre_ok = _es_pre_gatillo(item, forzar_pre=forzar_pre)
        comp_ok = _es_comprimida(item)
        if not (pre_ok or comp_ok or rama_default == "VERDE"):
            return

        carril_raw = str(item.get("carril") or item.get("rama") or item.get("fase") or rama_default).upper()
        es_verde = ("VERDE" in carril_raw) and not pre_ok
        score_val = a_float(item.get("score") or item.get("prioridad") or item.get("blindaje"), 80.0)
        p_ref = a_float(item.get("precio_entrada") or item.get("precio_ref") or item.get("precio_actual") or item.get("precio"), 0.0)
        sop_val = a_float(item.get("stop_loss") or item.get("limit_2") or item.get("soporte"), 0.0)
        senales_txt = str(item.get("senales") or item.get("accion") or item.get("estado") or origen_tag)

        destino = verdes_map if es_verde else rojas_map
        orden_dest = orden_verdes if es_verde else orden_rojas

        if tk in destino:
            prev = destino[tk]
            if origen_tag not in prev["origen_jefe"]:
                prev["origen_jefe"] = f"{prev['origen_jefe']} + {origen_tag}"
            prev["score"] = max(prev["score"], score_val) + 2.0
            if prev["precio_ref"] <= 0 and p_ref > 0:
                prev["precio_ref"] = p_ref
            if senales_txt and senales_txt not in prev["senales_cadena"]:
                prev["senales_cadena"] = f"{prev['senales_cadena']} | {senales_txt}"
        else:
            orden_dest.append(tk)
            destino[tk] = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "rama": "VERDE" if es_verde else "ROJO",
                "es_pre_gatillo": pre_ok,
                "es_comprimida": comp_ok,
                "score": score_val,
                "precio_ref": p_ref,
                "soporte_compresion": sop_val,
                "senales_cadena": senales_txt,
                "origen_jefe": origen_tag,
            }

    if isinstance(datos_preexp, dict) and datos_preexp:
        for it in (
            datos_preexp.get("top_10_potencial")
            or datos_preexp.get("candidatas_pre_explosion")
            or datos_preexp.get("monedas_comprimidas")
            or []
        ):
            _upsert(it, "ROJO", "PRE_EXPLOSION", forzar_pre=True)

    if isinstance(datos_matriz, dict) and datos_matriz:
        for it in (datos_matriz.get("ordenes_ejecutables") or []):
            _upsert(it, "ROJO", "MATRIZ_CENTRAL", forzar_pre=False)
        for it in (
            (datos_matriz.get("etapa_4_mesa_trader_rojas") or {}).get("ordenes_listas_p1_p2")
            or (datos_matriz.get("etapa_4_mesa_trader_rojas") or {}).get("top_10_priorizadas")
            or []
        ):
            _upsert(it, "ROJO", "MATRIZ_CENTRAL", forzar_pre=False)
        for it in (datos_matriz.get("etapa_3_mesa_trader_verdes") or []):
            _upsert(it, "VERDE", "MATRIZ_CENTRAL", forzar_pre=False)

    lista_rojas = sorted([rojas_map[t] for t in orden_rojas], key=lambda x: (-x["score"], x["ticker"]))
    lista_verdes = sorted([verdes_map[t] for t in orden_verdes], key=lambda x: (-x["score"], x["ticker"]))
    habilitados = list(dict.fromkeys([x["ticker"] for x in lista_rojas] + [x["ticker"] for x in lista_verdes]))

    firma_raw = json.dumps(
        [{"t": x["ticker"], "r": x["rama"], "o": x["origen_jefe"], "s": round(x["score"], 2)} for x in lista_rojas + lista_verdes],
        sort_keys=True,
        ensure_ascii=False,
    )
    firma = hashlib.sha256(firma_raw.encode("utf-8")).hexdigest()[:16]

    return {
        "rojas": lista_rojas[:15],
        "verdes": lista_verdes[:15],
        "habilitados": habilitados,
        "firma_cadena": firma,
    }


def consultar_espejo_binance_y_velas_5m(
    session: requests.Session,
    tickers_precio: list,
    tickers_klines_5m: list,
    cfg: ConfiguracionV69,
) -> dict:
    objetivos = [t for t in dict.fromkeys(normalizar_ticker(x) for x in (tickers_precio or [])) if t]
    if not objetivos:
        return {"mapa": {}, "analisis_5m": {}, "ganadoras_vivo": [], "live_ok": False}

    objetivos_set = set(objetivos)
    tickers_raw = None
    base_activa = BINANCE_BASE_URLS[0]

    for base in BINANCE_BASE_URLS:
        if len(objetivos) <= 25:
            syms_json = json.dumps([f"{t}USDT" for t in objetivos])
            data = _request_json_con_reintento(session, f"{base}/api/v3/ticker/24hr", params={"symbols": syms_json}, timeout=8.0)
            if isinstance(data, list) and data:
                tickers_raw = data
                base_activa = base
                break
        data = _request_json_con_reintento(session, f"{base}/api/v3/ticker/24hr", timeout=10.0)
        if isinstance(data, list) and data:
            tickers_raw = data
            base_activa = base
            break

    mapa = {}
    ganadoras = []
    for t in (tickers_raw or []):
        if not isinstance(t, dict):
            continue
        tk = normalizar_ticker(t.get("symbol"))
        if tk not in objetivos_set:
            continue
        precio = a_float(t.get("lastPrice"), 0.0)
        if precio <= 0:
            continue
        bid = a_float(t.get("bidPrice"), precio)
        ask = a_float(t.get("askPrice"), precio)
        spread_pct = round(((ask - bid) / ask) * 100.0, 3) if ask > 0 and ask >= bid else 0.0
        pct_24h = round(a_float(t.get("priceChangePercent"), 0.0), 2)
        vol_usdt = round(a_float(t.get("quoteVolume"), 0.0), 2)

        item = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "precio": precio,
            "bid": bid,
            "ask": ask,
            "spread_pct": spread_pct,
            "cambio_24h": pct_24h,
            "vol_usdt": vol_usdt,
        }
        mapa[tk] = item
        if pct_24h >= 8.0 and vol_usdt >= 100_000.0:
            ganadoras.append(item)

    analisis_5m = {}
    for tk in dict.fromkeys(normalizar_ticker(x) for x in (tickers_klines_5m or [])[:15]):
        if not tk or tk not in mapa:
            continue
        klines = _request_json_con_reintento(
            session,
            f"{base_activa}/api/v3/klines",
            params={"symbol": f"{tk}USDT", "interval": "5m", "limit": 60},
            timeout=6.0,
        )
        analisis_5m[tk] = _calcular_alineacion_5m_desde_klines(klines or [], cfg)

    ganadoras.sort(key=lambda x: (-x["cambio_24h"], -x["vol_usdt"]))
    return {"mapa": mapa, "analisis_5m": analisis_5m, "ganadoras_vivo": ganadoras[:12], "live_ok": bool(mapa)}


def consultar_top_ganadoras_binance_dia(session: requests.Session, top_n: int = 5) -> list:
    for base in BINANCE_BASE_URLS:
        data = _request_json_con_reintento(session, f"{base}/api/v3/ticker/24hr", timeout=8.0)
        if isinstance(data, list) and data:
            filtradas = []
            for t in data:
                if not isinstance(t, dict):
                    continue
                sym = str(t.get("symbol") or "")
                if not sym.endswith("USDT"):
                    continue
                tk = normalizar_ticker(sym)
                if not tk:
                    continue
                vol_usdt = a_float(t.get("quoteVolume"), 0.0)
                if vol_usdt < 1_000_000:
                    continue
                cambio = a_float(t.get("priceChangePercent"), 0.0)
                precio = a_float(t.get("lastPrice"), 0.0)
                if precio > 0 and cambio > 0:
                    filtradas.append({
                        "ticker": tk,
                        "cambio_24h": round(cambio, 2),
                        "precio": precio,
                        "vol_usdt": round(vol_usdt, 0),
                    })
            filtradas.sort(key=lambda x: -x["cambio_24h"])
            return filtradas[:top_n]
    return []


def evaluar_proteccion_y_salida_pico(
    precio_entrada: float,
    pico_subida: float,
    precio_actual: float,
    precio_anterior: float,
    cfg: ConfiguracionV69,
    soporte_inicial: float = 0.0,
) -> dict:
    if precio_entrada <= 0 or precio_actual <= 0:
        return {"stop_activo": 0.0, "debe_cerrar": False, "motivo_cierre": "", "tipo_salida": "", "etapa": "SIN_DATOS", "max_subida_pct": 0.0, "retroceso_pico_pct": 0.0}

    max_subida_pct = max(0.0, ((pico_subida - precio_entrada) / precio_entrada) * 100.0)
    retroceso_pico_pct = max(0.0, ((pico_subida - precio_actual) / pico_subida) * 100.0) if pico_subida > 0 else 0.0
    rend_actual_pct = ((precio_actual - precio_entrada) / precio_entrada) * 100.0

    stop_duro = precio_entrada * (1.0 - cfg.stop_perdida_max_pct / 100.0)
    if 0 < soporte_inicial < precio_entrada:
        dist_sop = ((precio_entrada - soporte_inicial) / precio_entrada) * 100.0
        if 0.2 <= dist_sop <= cfg.stop_perdida_max_pct:
            stop_duro = max(stop_duro, soporte_inicial)

    en_ganancia_protegida = max_subida_pct >= cfg.activacion_tolerancia_cero_pct
    piso_tol_cero = precio_entrada * (1.0 + cfg.blindaje_piso_real_pct / 100.0) if en_ganancia_protegida else stop_duro
    nivel_salida_pico = pico_subida * (1.0 - cfg.retroceso_pico_salida_pct / 100.0)
    stop_activo = max(stop_duro, piso_tol_cero, nivel_salida_pico if en_ganancia_protegida else stop_duro)
    no_sigue_subiendo = (precio_anterior <= 0) or (precio_actual <= precio_anterior)

    if precio_actual <= stop_duro:
        return {
            "stop_activo": round(stop_duro, 8),
            "debe_cerrar": True,
            "motivo_cierre": f"Límite pérdida máx -{cfg.stop_perdida_max_pct:.2f}% ({rend_actual_pct:+.2f}%)",
            "tipo_salida": "STOP_MAX_1PCT",
            "etapa": "CORTE_TOPE_1PCT",
            "max_subida_pct": round(max_subida_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
        }

    if en_ganancia_protegida and precio_actual <= piso_tol_cero:
        return {
            "stop_activo": round(stop_activo, 8),
            "debe_cerrar": True,
            "motivo_cierre": f"Tolerancia 0 a pérdida (+{cfg.blindaje_piso_real_pct:.2f}% asegurado | máx +{max_subida_pct:.2f}%)",
            "tipo_salida": "TOLERANCIA_CERO_PISO",
            "etapa": "CIERRE_TOLERANCIA_0",
            "max_subida_pct": round(max_subida_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
        }

    if en_ganancia_protegida and retroceso_pico_pct >= cfg.retroceso_pico_salida_pct and no_sigue_subiendo:
        return {
            "stop_activo": round(stop_activo, 8),
            "debe_cerrar": True,
            "motivo_cierre": (
                f"Salida desde máximo: tocó +{max_subida_pct:.2f}% y retrocedió -{retroceso_pico_pct:.2f}% "
                f"(>= {cfg.retroceso_pico_salida_pct:.2f}%) sin continuar -> cierra en {rend_actual_pct:+.2f}%"
            ),
            "tipo_salida": "SALIDA_RETROCESO_PICO_030",
            "etapa": "CIERRE_MAXIMO_PICO",
            "max_subida_pct": round(max_subida_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
        }

    etapa = (
        f"SIN_TECHO (+{max_subida_pct:.2f}% máx | salida -{cfg.retroceso_pico_salida_pct:.2f}% pico | tol.0)"
        if en_ganancia_protegida
        else f"INICIO (stop máx -{cfg.stop_perdida_max_pct:.2f}% | tol.0 al +{cfg.activacion_tolerancia_cero_pct:.2f}%)"
    )
    return {
        "stop_activo": round(stop_activo, 8),
        "debe_cerrar": False,
        "motivo_cierre": "",
        "tipo_salida": "",
        "etapa": etapa,
        "max_subida_pct": round(max_subida_pct, 2),
        "retroceso_pico_pct": round(retroceso_pico_pct, 2),
    }


def _moneda_en_enfriamiento_o_vetada(tk: str, aprendizaje: dict, cfg: ConfiguracionV69, ahora_ts: float) -> tuple:
    penal = (aprendizaje.get("aprendizaje_por_moneda") or {}).get(tk) or {}
    cortes_prev = int(a_float(penal.get("cortes_contra"), 0))
    if cortes_prev >= cfg.max_cortes_veto_moneda or "VETADA" in str(penal.get("regla_aprendida") or "").upper():
        return True, f"RUIDO_O_CORTE: VETADA ({cortes_prev}/{cfg.max_cortes_veto_moneda} cortes)"
    ultimo_corte_epoch = a_float(penal.get("ultimo_corte_epoch"), 0.0)
    if ultimo_corte_epoch > 0:
        restante_min = (cfg.enfriamiento_corte_min * 60.0 - (ahora_ts - ultimo_corte_epoch)) / 60.0
        if restante_min > 0:
            return True, f"RUIDO_O_CORTE: enfriando {restante_min:.0f}m tras corte"
    return False, ""


def _registrar_cierre_operacion(
    aprendizaje: dict,
    trader_id: str,
    ticker: str,
    precio_entrada: float,
    pico_subida: float,
    precio_salida: float,
    pnl_usd: float,
    tipo_salida: str,
    detalle: str,
    ts_art: str,
    cfg: ConfiguracionV69,
):
    rend_pct = round(((precio_salida - precio_entrada) / precio_entrada) * 100.0, 2) if precio_entrada > 0 else 0.0
    max_subida_pct = round(max(0.0, ((pico_subida - precio_entrada) / precio_entrada) * 100.0), 2) if precio_entrada > 0 else 0.0
    es_ganancia = pnl_usd > 0

    aprendizaje["trades_cerrados"] = int(a_float(aprendizaje.get("trades_cerrados"), 0)) + 1
    if es_ganancia:
        aprendizaje["ganadoras"] = int(a_float(aprendizaje.get("ganadoras"), 0)) + 1
    else:
        aprendizaje["perdedoras"] = int(a_float(aprendizaje.get("perdedoras"), 0)) + 1

    aprendizaje["pnl_cerrado_sprint_usd"] = round(a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0) + pnl_usd, 2)
    pnl_tr = aprendizaje.setdefault("pnl_cerrado_por_trader", {})
    pnl_tr[trader_id] = round(a_float(pnl_tr.get(trader_id), 0.0) + pnl_usd, 2)

    if not es_ganancia:
        deudas = aprendizaje.setdefault("deuda_recuperacion_trader", {})
        deudas[trader_id] = round(a_float(deudas.get(trader_id), 0.0) + abs(pnl_usd), 2)

        por_moneda = aprendizaje.setdefault("aprendizaje_por_moneda", {})
        info_m = dict(por_moneda.get(ticker) or {})
        cortes = int(a_float(info_m.get("cortes_contra"), 0)) + 1
        info_m["cortes_contra"] = cortes
        info_m["ultimo_corte_epoch"] = time.time()
        info_m["regla_aprendida"] = (
            f"VETADA tras {cortes} cortes ({rend_pct:+.2f}%)"
            if cortes >= cfg.max_cortes_veto_moneda
            else f"Enfriamiento {cfg.enfriamiento_corte_min:.0f}m ({cortes}/{cfg.max_cortes_veto_moneda} cortes)"
        )
        por_moneda[ticker] = info_m

        bitacora = aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])
        bitacora.insert(0, {
            "hora": ts_art,
            "trader": trader_id,
            "ticker": ticker,
            "precio_entrada": precio_entrada,
            "pico": pico_subida,
            "precio_corte": precio_salida,
            "var_pct": rend_pct,
            "pnl_usd": round(pnl_usd, 2),
            "aprendizaje": f"{detalle} | {info_m['regla_aprendida']}",
        })
        del bitacora[100:]
    else:
        deudas = aprendizaje.setdefault("deuda_recuperacion_trader", {})
        if a_float(deudas.get(trader_id), 0.0) > 0:
            deudas[trader_id] = round(max(0.0, a_float(deudas.get(trader_id), 0.0) - pnl_usd), 2)

    historial = aprendizaje.setdefault("historial_cierres", [])
    historial.insert(0, {
        "hora_cierre": ts_art,
        "trader": trader_id,
        "ticker": ticker,
        "tipo_salida": tipo_salida,
        "precio_entrada": precio_entrada,
        "pico_subida": pico_subida,
        "max_subida_pct": max_subida_pct,
        "precio_salida": precio_salida,
        "rend_pct": rend_pct,
        "pnl_usd": round(pnl_usd, 2),
        "detalle": detalle,
    })
    del historial[150:]

    obs = aprendizaje.setdefault("observacion_post_cierre", [])
    obs.insert(0, {
        "hora_cierre": ts_art,
        "trader": trader_id,
        "ticker": ticker,
        "precio_entrada": precio_entrada,
        "precio_cierre": precio_salida,
        "pct_final": rend_pct,
        "ganancia_total_usd": round(pnl_usd, 2),
        "precio_vivo_post": precio_salida,
        "tendencia_post": "EN_OBSERVACION",
    })
    del obs[50:]


def gestionar_traders_con_cola_y_4_estados(
    traders_previos: list,
    candidatas_jefe: list,
    mapa_mercado: dict,
    analisis_5m: dict,
    aprendizaje: dict,
    es_carril_rojo: bool,
    ts_art: str,
    cfg: ConfiguracionV69,
) -> list:
    prefijo = "TRADER_ROJO" if es_carril_rojo else "TRADER_VERDE"
    prev_por_nombre = {str(t.get("trader")): t for t in (traders_previos or []) if isinstance(t, dict) and t.get("trader")}
    ahora_ts = time.time()

    tickers_en_uso = set()
    traders_actualizados = [None] * cfg.traders_por_grupo

    for i in range(cfg.traders_por_grupo):
        nombre_tr = f"{prefijo}_{i + 1}"
        prev = prev_por_nombre.get(nombre_tr) or {}
        tk = normalizar_ticker(prev.get("ticker"))
        p_ent = a_float(prev.get("precio_entrada"), 0.0)
        fraccion_viva = a_float(prev.get("fraccion_viva"), 1.0 if (tk and p_ent > 0) else 0.0)
        estado_prev = str(prev.get("estado") or "")

        esta_abierta = (
            bool(tk)
            and p_ent > 0
            and fraccion_viva > 0.01
            and not estado_prev.startswith(("COMPRESION", "EXTENDIDA", "RUIDO_O_CORTE", "ESPERANDO_"))
        )
        if not esta_abierta:
            continue

        m = mapa_mercado.get(tk) or {}
        p_prev = a_float(prev.get("precio_actual"), p_ent)
        p_act = a_float(m.get("precio"), p_prev)
        var_24h = a_float(m.get("cambio_24h"), a_float(prev.get("var_24h"), 0.0))
        pico = max(a_float(prev.get("pico_subida"), p_ent), p_act, p_ent)
        soporte_ini = a_float(prev.get("soporte_compresion"), 0.0)
        asig_usd = a_float(prev.get("asignacion_usd"), cfg.asignacion_usd_default)
        rend_actual_pct = ((p_act - p_ent) / p_ent) * 100.0

        eval_sal = evaluar_proteccion_y_salida_pico(p_ent, pico, p_act, p_prev, cfg, soporte_ini)
        if eval_sal["debe_cerrar"]:
            pnl_op = round((asig_usd * fraccion_viva) * (rend_actual_pct / 100.0), 2)
            _registrar_cierre_operacion(
                aprendizaje, nombre_tr, tk, p_ent, pico, p_act, pnl_op,
                eval_sal["tipo_salida"], eval_sal["motivo_cierre"], ts_art, cfg
            )
            continue

        pnl_vivo = round((asig_usd * fraccion_viva) * (rend_actual_pct / 100.0), 2)
        tickers_en_uso.add(tk)
        traders_actualizados[i] = {
            "trader": nombre_tr,
            "ranking_opcion": i + 1,
            "estado": f"OPERANDO_SIN_TECHO ({eval_sal['etapa']})",
            "estado_grafico": "IGNICION_ACTIVA",
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "pct_vivo": "100%",
            "fraccion_viva": 1.0,
            "fase": "ROJO" if es_carril_rojo else "VERDE",
            "score": a_float(prev.get("score"), 80.0),
            "alineacion_5m": prev.get("alineacion_5m", "2/4+"),
            "lectura_tecnica_5m": f"Máx=+{eval_sal['max_subida_pct']:.2f}% | Retroceso={eval_sal['retroceso_pico_pct']:.2f}% | Gatillo=-{cfg.retroceso_pico_salida_pct:.2f}%",
            "deuda_recuperacion_usd": a_float((aprendizaje.get("deuda_recuperacion_trader") or {}).get(nombre_tr), 0.0),
            "precio_entrada": p_ent,
            "soporte_compresion": soporte_ini,
            "pico_subida": pico,
            "max_subida_pct": eval_sal["max_subida_pct"],
            "retroceso_pico_pct": eval_sal["retroceso_pico_pct"],
            "rend_actual_pct": round(rend_actual_pct, 2),
            "precio_actual": p_act,
            "stop_loss": eval_sal["stop_activo"],
            "pnl_vivo_usd": pnl_vivo,
            "cola_cupo": prev.get("cola_cupo", []),
            "siguiente_relevo": "",
            "asignacion_usd": asig_usd,
            "var_24h": var_24h,
        }

    disponibles = [c for c in (candidatas_jefe or []) if c.get("ticker") and c["ticker"] not in tickers_en_uso]
    cursor = 0
    for i in range(cfg.traders_por_grupo):
        nombre_tr = f"{prefijo}_{i + 1}"
        deuda_tr = a_float((aprendizaje.get("deuda_recuperacion_trader") or {}).get(nombre_tr), 0.0)

        cola_cupo = []
        while len(cola_cupo) < cfg.cola_monedas_por_cupo and cursor < len(disponibles):
            cand = disponibles[cursor]
            cursor += 1
            if cand["ticker"] not in tickers_en_uso:
                cola_cupo.append(cand)

        cola_txt = " -> ".join(f"#{idx+1} {c['ticker']}" for idx, c in enumerate(cola_cupo)) or "Sin cola"

        if traders_actualizados[i] is not None:
            traders_actualizados[i]["cola_cupo"] = [c["ticker"] for c in cola_cupo]
            traders_actualizados[i]["siguiente_relevo"] = (
                f"{cola_cupo[0]['ticker']} @ {fmt_precio(cola_cupo[0]['precio_actual'])}" if cola_cupo else "Esperando cola Jefe"
            )
            continue

        asignada = None
        en_espera_cand = None
        estado_espera = "ESPERANDO_PREGATILLO_COMPRIMIDA"
        detalle_espera = "Esperando señales de Pre-Explosión / Matriz Central"

        for idx_c, cand in enumerate(cola_cupo):
            tk = cand["ticker"]
            if tk in tickers_en_uso:
                continue
            bloqueada, mot_bloq = _moneda_en_enfriamiento_o_vetada(tk, aprendizaje, cfg, ahora_ts)
            if bloqueada:
                estado_espera = mot_bloq
                detalle_espera = mot_bloq
                continue

            if es_carril_rojo and a_float(cand.get("var_24h"), 0.0) > cfg.techo_cambio_24h_entrada_pct:
                estado_espera = f"EXTENDIDA: {tk} (+{a_float(cand.get('var_24h')):.1f}% 24h)"
                detalle_espera = f"Anti-FOMO: {tk} superó techo 24h ({cfg.techo_cambio_24h_entrada_pct}%)"
                continue

            info_5m = analisis_5m.get(tk) or {
                "estado_grafico": "COMPRESION",
                "alineacion_txt": "—",
                "disparo_balanceado_ok": False,
                "detalle": "Evaluando velas 5m",
            }
            est_g = info_5m["estado_grafico"]

            if est_g == "IGNICION_TEMPRANA" and info_5m.get("disparo_balanceado_ok"):
                asignada = (cand, info_5m, idx_c + 1)
                break
            elif est_g == "COMPRESION" and en_espera_cand is None:
                en_espera_cand = (cand, info_5m, idx_c + 1)
            else:
                estado_espera = f"{est_g}: {tk}"
                detalle_espera = info_5m.get("detalle", est_g)

        if asignada:
            cand, info_5m, pos_cola = asignada
            tk = cand["ticker"]
            tickers_en_uso.add(tk)
            p_ent = a_float(cand["precio_actual"], 0.0)
            soporte_ini = a_float(cand.get("soporte_compresion"), 0.0)
            eval_ini = evaluar_proteccion_y_salida_pico(p_ent, p_ent, p_ent, p_ent, cfg, soporte_ini)
            relevos_cola = [c for c in cola_cupo if c["ticker"] != tk]
            traders_actualizados[i] = {
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": f"ENTRADA_IGNICION_TEMPRANA (#{pos_cola} {tk})",
                "estado_grafico": "IGNICION_TEMPRANA",
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "pct_vivo": "100%",
                "fraccion_viva": 1.0,
                "fase": "ROJO" if es_carril_rojo else "VERDE",
                "score": cand["score"],
                "alineacion_5m": info_5m["alineacion_txt"],
                "lectura_tecnica_5m": info_5m["detalle"],
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": p_ent,
                "soporte_compresion": soporte_ini,
                "pico_subida": p_ent,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "rend_actual_pct": 0.0,
                "precio_actual": p_ent,
                "stop_loss": eval_ini["stop_activo"],
                "pnl_vivo_usd": 0.0,
                "cola_cupo": [c["ticker"] for c in cola_cupo],
                "siguiente_relevo": f"{relevos_cola[0]['ticker']} @ {fmt_precio(relevos_cola[0]['precio_actual'])}" if relevos_cola else "Cola completa",
                "asignacion_usd": cfg.asignacion_usd_default,
                "var_24h": a_float(cand.get("var_24h"), 0.0),
            }
        elif en_espera_cand:
            cand, info_5m, pos_cola = en_espera_cand
            tk = cand["ticker"]
            tickers_en_uso.add(tk)
            traders_actualizados[i] = {
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": f"COMPRESION_ARMADA (#{pos_cola} {tk} esperando gatillo 2/4+)",
                "estado_grafico": "COMPRESION",
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "pct_vivo": "0%",
                "fraccion_viva": 0.0,
                "fase": "ROJO" if es_carril_rojo else "VERDE",
                "score": cand["score"],
                "alineacion_5m": info_5m["alineacion_txt"],
                "lectura_tecnica_5m": f"{info_5m['detalle']} | Cola: {cola_txt}",
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": 0.0,
                "soporte_compresion": a_float(cand.get("soporte_compresion"), 0.0),
                "pico_subida": 0.0,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "rend_actual_pct": 0.0,
                "precio_actual": a_float(cand.get("precio_actual"), 0.0),
                "stop_loss": 0.0,
                "pnl_vivo_usd": 0.0,
                "cola_cupo": [c["ticker"] for c in cola_cupo],
                "siguiente_relevo": cola_txt,
                "asignacion_usd": cfg.asignacion_usd_default,
                "var_24h": a_float(cand.get("var_24h"), 0.0),
            }
        else:
            traders_actualizados[i] = {
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": estado_espera,
                "estado_grafico": "ESPERANDO_COLA",
                "ticker": "—",
                "symbol": "—",
                "pct_vivo": "0%",
                "fraccion_viva": 0.0,
                "fase": "ROJO" if es_carril_rojo else "VERDE",
                "score": 0.0,
                "alineacion_5m": "—",
                "lectura_tecnica_5m": f"{detalle_espera} | Cola: {cola_txt}",
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": 0.0,
                "soporte_compresion": 0.0,
                "pico_subida": 0.0,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "rend_actual_pct": 0.0,
                "precio_actual": 0.0,
                "stop_loss": 0.0,
                "pnl_vivo_usd": 0.0,
                "cola_cupo": [c["ticker"] for c in cola_cupo],
                "siguiente_relevo": cola_txt,
                "asignacion_usd": cfg.asignacion_usd_default,
                "var_24h": 0.0,
            }

    return traders_actualizados


def actualizar_cerebro_ia_aprendiz(aprendizaje: dict, traders_rojos: list, ganadoras_dia: list, datos_preexp: dict, ts_art: str) -> dict:
    cerebro = dict(aprendizaje.get("cerebro_ia_aprendiz") or {})
    total_ops = int(a_float(aprendizaje.get("trades_cerrados"), 0))
    gan_ops = int(a_float(aprendizaje.get("ganadoras"), 0))
    per_ops = int(a_float(aprendizaje.get("perdedoras"), 0))
    cierres = aprendizaje.get("historial_cierres") or []

    top_tickers_dia = [f"{g['ticker']} (+{g['cambio_24h']:.1f}%)" for g in (ganadoras_dia or [])[:3]]
    coincidencias_preexp = []
    texto_preexp = json.dumps(datos_preexp or {}, ensure_ascii=False).upper()
    for g in (ganadoras_dia or [])[:5]:
        if g["ticker"] in texto_preexp:
            coincidencias_preexp.append(g["ticker"])

    xp_ops = min(40.0, total_ops * 2.5)
    xp_autopsia = min(30.0, a_float(cerebro.get("autopsias_realizadas"), 0.0) + (3.0 if ganadoras_dia else 0.0))
    winrate = (gan_ops / total_ops) if total_ops > 0 else 0.0
    xp_acierto = round(winrate * 30.0, 1) if total_ops >= 3 else 5.0
    madurez_pct = round(min(100.0, xp_ops + xp_autopsia + xp_acierto), 1)

    if madurez_pct < 35.0:
        etapa_ia = "BEBÉ IA (Observando y tomando nota)"
    elif madurez_pct < 75.0:
        etapa_ia = "APRENDIZ IA (Co-piloto validando entradas)"
    else:
        etapa_ia = "IA AUTÓNOMA LISTA (Habilitada para operar y relevar)"

    if per_ops > gan_ops and cierres:
        ult_p = next((c for c in cierres if a_float(c.get("pnl_usd")) < 0), None)
        tk_p = ult_p.get("ticker") if ult_p else "—"
        leccion = f"Evitar entradas sin volumen 5m >= 1.5x (corte detectado en {tk_p})."
    elif gan_ops > 0:
        leccion = "Confirmado: dejar correr sin techo y cortar en -0.30% desde pico protege ganancia."
    else:
        leccion = "Estudiando arranque de ganadoras del día para calibrar gatillo 5m."

    if coincidencias_preexp:
        leccion += f" Pre-Explosión anticipó: {', '.join(coincidencias_preexp)}."

    notas_traders = []
    for t in traders_rojos:
        tid = t.get("trader")
        tk = t.get("ticker") or "—"
        if str(t.get("estado") or "").startswith(("OPERANDO", "ENTRADA_")) and tk != "—":
            notas_traders.append(f"{tid} operando {tk} ({a_float(t.get('rend_actual_pct')):+.2f}%)")
        else:
            notas_traders.append(f"{tid} esperando gatillo limpio")

    cerebro.update({
        "actualizado_art": ts_art,
        "madurez_pct": madurez_pct,
        "etapa_ia": etapa_ia,
        "autopsias_realizadas": round(xp_autopsia, 1),
        "ganadoras_dia_top": top_tickers_dia,
        "coincidencias_preexp": coincidencias_preexp,
        "leccion_del_dia": leccion,
        "nota_traders_hoy": " | ".join(notas_traders),
    })
    aprendizaje["cerebro_ia_aprendiz"] = cerebro
    return cerebro


def construir_resumen_ejecutivo_html(est: dict, cfg: ConfiguracionV69) -> str:
    ts_art = html.escape(str(est.get("actualizado_art") or ""))
    apr = ((est.get("vineta_4_aprendizaje_y_calculadora") or {}).get("aprendizaje") or {})
    cerebro = apr.get("cerebro_ia_aprendiz") or {}

    rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    cierres = (est.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or []
    pnl_por_tr = apr.get("pnl_cerrado_por_trader") or {}

    cobrado_3_tr = round(sum(a_float(pnl_por_tr.get(t.get("trader")), 0.0) for t in rojas), 2)
    vivo_3_tr = round(sum(a_float(t.get("pnl_vivo_usd"), 0.0) for t in rojas), 2)
    acumulado_total = round(cobrado_3_tr + vivo_3_tr, 2)

    perdidas_3_tr = round(sum(
        a_float(c.get("pnl_usd"), 0.0) for c in cierres
        if str(c.get("trader") or "").startswith("TRADER_ROJO") and a_float(c.get("pnl_usd"), 0.0) < 0
    ), 2)

    meta = cfg.meta_semanal_usd
    falta_meta = max(0.0, round(meta - acumulado_total, 2))

    bloque_top = [
        f"🎯 <b>MONTO META: ${meta:,.2f} USD</b>",
        f"💰 <b>ACUMULADO TOTAL (3 TRADERS): {acumulado_total:+.2f} USD</b> (Cobrado: {cobrado_3_tr:+.2f}$ | Vivo: {vivo_3_tr:+.2f}$)",
        f"📉 <b>MONTO TOTAL PÉRDIDA: {perdidas_3_tr:+.2f} USD</b>",
        f"⏳ <b>FALTA PARA LA META: ${falta_meta:,.2f} USD</b>",
    ]

    traders_lines = ["", "📊 <b>ESTADO DE LOS 3 TRADERS:</b>"]
    for t in rojas:
        tid = str(t.get("trader") or "")
        cob_t = a_float(pnl_por_tr.get(tid), 0.0)
        viv_t = a_float(t.get("pnl_vivo_usd"), 0.0)
        tot_t = round(cob_t + viv_t, 2)
        color_emoji = "🔴" if tot_t < 0 else "🟢"
        tk = html.escape(str(t.get("ticker") or "—"))

        if str(t.get("estado") or "").startswith(("OPERANDO", "ENTRADA_")) and tk != "—":
            p_ent = fmt_precio(t.get("precio_entrada"))
            p_act = fmt_precio(t.get("precio_actual"))
            rend = a_float(t.get("rend_actual_pct"), 0.0)
            pico = a_float(t.get("max_subida_pct"), 0.0)
            traders_lines.append(
                f"{color_emoji} <b>{html.escape(tid)}</b>: <b>{tot_t:+.2f} USD</b> | "
                f"<code>{tk}</code> Ent <code>{p_ent}</code> → Act <code>{p_act}</code> (<b>{rend:+.2f}%</b> | Pico +{pico:.2f}%)"
            )
        else:
            est_txt = html.escape(str(t.get("estado") or "Buscando entrada"))
            relevo = html.escape(str(t.get("siguiente_relevo") or "—"))
            traders_lines.append(
                f"{color_emoji} <b>{html.escape(tid)}</b>: <b>{tot_t:+.2f} USD</b> | {est_txt} (Cola: {relevo})"
            )

    madurez = a_float(cerebro.get("madurez_pct"), 5.0)
    etapa = html.escape(str(cerebro.get("etapa_ia") or "BEBÉ IA (Observando y tomando nota)"))
    gan_dia = ", ".join(cerebro.get("ganadoras_dia_top") or []) or "Analizando mercado..."
    leccion = html.escape(str(cerebro.get("leccion_del_dia") or "Registrando operaciones del día..."))
    nota_hoy = html.escape(str(cerebro.get("nota_traders_hoy") or "Monitoreando los 3 traders"))

    ia_lines = [
        "",
        f"🧠 <b>REPORTE IA APRENDIZ • Madurez: {madurez:.1f}%</b>",
        f"• Estado: <i>{etapa}</i>",
        f"• Bitácora hoy: {nota_hoy}",
        f"• Autopsia ganadoras del día: <code>{html.escape(gan_dia)}</code>",
        f"• Aprendizaje aplicado: {leccion}",
    ]

    lines = [
            f"🤖 <b>REPORTE TRADER IA</b> • <code>{ts_art}</code>",
            "",
            "<blockquote>" + "\n".join(bloque_top) + "</blockquote>",
        ] + traders_lines + ia_lines
    return "\n".join(lines)
def escribir_json_atomico(ruta: str, payload: dict) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta and not os.path.exists(carpeta):
        os.makedirs(carpeta, exist_ok=True)
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except Exception:
                pass


def escribir_texto_atomico(ruta: str, texto: str) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta and not os.path.exists(carpeta):
        os.makedirs(carpeta, exist_ok=True)
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(texto)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except Exception:
                pass


def _a_numero_o_mantener(val):
    if isinstance(val, bool) or val is None:
        return val
    if isinstance(val, (int, float)):
        return float(val) if math.isfinite(float(val)) else 0.0
    s = str(val).strip()
    if not s or s == "—":
        return val
    try:
        f = float(s.replace(",", "."))
        return f if math.isfinite(f) else val
    except ValueError:
        return val


def _formato_precio_excel(val) -> str:
    if not isinstance(val, (int, float)) or isinstance(val, bool):
        return "General"
    v = abs(float(val))
    if v == 0:
        return "$#,##0.00"
    if v < 0.01:
        return "$0.00000000"
    if v < 1:
        return "$0.00000"
    return "$#,##0.00"


def generar_excel_8_pestanas(est: dict, ruta_excel: str) -> str:
    wb = Workbook()
    wb.remove(wb.active)
    ts_art = str(est.get("actualizado_art") or ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"))

    font_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")
    fill_banner = PatternFill(fill_type="solid", start_color="FF0F172A", end_color="FF0F172A")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    fill_header = PatternFill(fill_type="solid", start_color="FF1E293B", end_color="FF1E293B")
    font_data = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
    font_data_bold = Font(name="Calibri", size=10, bold=True, color="FF0F172A")
    fill_verde = PatternFill(fill_type="solid", start_color="FFDCFCE7", end_color="FFDCFCE7")
    fill_amarillo = PatternFill(fill_type="solid", start_color="FFFEF3C7", end_color="FFFEF3C7")
    fill_rojo = PatternFill(fill_type="solid", start_color="FFFEE2E2", end_color="FFFEE2E2")
    fill_azul = PatternFill(fill_type="solid", start_color="FFDBEAFE", end_color="FFDBEAFE")
    fill_resumen = PatternFill(fill_type="solid", start_color="FFE2E8F0", end_color="FFE2E8F0")
    thin_side = Side(style="thin", color="FFCBD5E1")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def _hoja_tabla(nombre: str, banner: str, headers: list, filas: list, fill=None, formatos_col: dict = None):
        formatos_col = formatos_col or {}
        ws = wb.create_sheet(nombre)
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        c = ws.cell(1, 1, banner)
        c.font = font_banner
        c.fill = fill_banner
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 24
        ws.row_dimensions[3].height = 24

        max_len_por_col = {idx: max(len(str(h)), 12) for idx, h in enumerate(headers, 1)}

        for idx, h in enumerate(headers, 1):
            ch = ws.cell(3, idx, h)
            ch.font = font_header
            ch.fill = fill_header
            ch.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ch.border = border_cell

        filas_limpias = filas if filas else [["Sin registros en este ciclo"] + [""] * (len(headers) - 1)]
        for r_idx, fila in enumerate(filas_limpias, 4):
            max_lineas = 1
            for c_idx in range(1, len(headers) + 1):
                raw_val = fila[c_idx - 1] if c_idx - 1 < len(fila) else ""
                val = _a_numero_o_mantener(raw_val)
                cc = ws.cell(r_idx, c_idx, val)
                cc.font = font_data_bold if c_idx == 1 else font_data
                if fill is not None:
                    cc.fill = fill
                cc.border = border_cell

                fmt_especifico = formatos_col.get(c_idx)
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    cc.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
                    if fmt_especifico == "precio":
                        cc.number_format = _formato_precio_excel(val)
                    elif fmt_especifico:
                        cc.number_format = fmt_especifico
                    else:
                        cc.number_format = "0.00"
                else:
                    cc.alignment = Alignment(
                        horizontal="left" if c_idx > 1 else "center",
                        vertical="center",
                        wrap_text=True,
                    )

                txt_str = str(val if val is not None else "")
                lineas_celda = max(1, math.ceil(len(txt_str) / 28))
                max_lineas = max(max_lineas, lineas_celda)
                max_len_por_col[c_idx] = min(55, max(max_len_por_col[c_idx], min(len(txt_str) + 4, 55)))

            ws.row_dimensions[r_idx].height = max(20, max_lineas * 15 + 4)

        for i in range(1, len(headers) + 1):
            col_l = ws.cell(3, i).column_letter
            ws.column_dimensions[col_l].width = max_len_por_col[i]
        return ws

    v1 = (est.get("vineta_1_grupo_trader_verde") or {}).get("traders") or []
    _hoja_tabla(
        "1_GRUPO_TRADER_VERDE",
        f"VIÑETA 1 • TRADERS VERDES (4 ESTADOS • BALANCEADO • SIN TECHO SUBIDA) • {ts_art}",
        ["Trader", "Estado Gráfico", "Estado", "Moneda", "Entrada ($)", "Actual ($)", "PnL ($)", "Gatillo Salida ($)", "Cola Cupo"],
        [
            [
                t.get("trader"), t.get("estado_grafico"), t.get("estado"), t.get("ticker"),
                t.get("precio_entrada"), t.get("precio_actual"), t.get("pnl_vivo_usd"),
                t.get("stop_loss"), ", ".join(t.get("cola_cupo") or []),
            ]
            for t in v1
        ],
        fill_verde,
        formatos_col={5: "precio", 6: "precio", 7: "+$#,##0.00;-$#,##0.00;$0.00", 8: "precio"},
    )

    v2 = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    _hoja_tabla(
        "2_GRUPO_TRADER_ROJO",
        f"VIÑETA 2 • TRADERS ROJOS (4 ESTADOS • BALANCEADO 2/4+VOL1.5x • SALIDA -0.30% PICO) • {ts_art}",
        ["Trader", "Estado Gráfico", "Estado", "Moneda", "Alin 5m", "Entrada ($)", "Pico ($)", "Max %", "Retroceso %", "Actual ($)", "Gatillo Salida ($)", "PnL ($)", "Cola Cupo"],
        [
            [
                t.get("trader"), t.get("estado_grafico"), t.get("estado"), t.get("ticker"),
                t.get("alineacion_5m"), t.get("precio_entrada"), t.get("pico_subida"),
                t.get("max_subida_pct"), t.get("retroceso_pico_pct"), t.get("precio_actual"),
                t.get("stop_loss"), t.get("pnl_vivo_usd"), ", ".join(t.get("cola_cupo") or []),
            ]
            for t in v2
        ],
        fill_amarillo,
        formatos_col={6: "precio", 7: "precio", 8: "0.00", 9: "0.00", 10: "precio", 11: "precio", 12: "+$#,##0.00;-$#,##0.00;$0.00"},
    )

    mesa_r = (est.get("vineta_3_mesa_limpia_jefe") or {}).get("rojas") or []
    _hoja_tabla(
        "3_MESA_LIMPIA_JEFE",
        f"VIÑETA 3 • MESA ESPEJO EN VIVO (PRE-EXPLOSIÓN + MATRIZ CENTRAL + 5M) • {ts_art}",
        ["Moneda", "Estado Gráfico 5m", "Alin 5m", "Vol 5m", "RSI 5m", "Precio ($)", "Var 24h %", "Cadena / Condición"],
        [
            [
                x.get("ticker"), x.get("estado_grafico"), x.get("alineacion_5m"),
                x.get("vol_surge_5m"), x.get("rsi_5m"), x.get("precio_ref"),
                x.get("var_24h"), x.get("motivo_jefe"),
            ]
            for x in mesa_r
        ],
        fill_rojo,
        formatos_col={4: "0.00", 5: "0.00", 6: "precio", 7: "+0.00;-0.00;0.00"},
    )

    calc = ((est.get("vineta_4_aprendizaje_y_calculadora") or {}).get("calculadora_meta") or {})
    filas_calc = []
    fila_por_clave = {}
    fila_actual = 4
    for k, v in calc.items():
        val_num = _a_numero_o_mantener(v)
        filas_calc.append([k, val_num])
        fila_por_clave[str(k)] = fila_actual
        fila_actual += 1

    ws4 = _hoja_tabla(
        "4_APRENDIZAJE_CALCULADORA",
        f"VIÑETA 4 • CALCULADORA Y PARÁMETROS ACTIVOS • {ts_art}",
        ["Parámetro / Métrica", "Valor"],
        filas_calc,
        fill_amarillo,
    )

    claves_usd = {
        "capital_base_usd", "capital_por_trader_usd", "meta_semanal_usd",
        "pnl_cerrado_sprint_usd", "pnl_flotante_vivo_usd", "pnl_neto_semana_usd",
        "deuda_recuperacion_activa_usd",
    }
    for clave, r_num in fila_por_clave.items():
        celda_b = ws4.cell(r_num, 2)
        if isinstance(celda_b.value, (int, float)) and not isinstance(celda_b.value, bool):
            celda_b.alignment = Alignment(horizontal="right", vertical="center")
            celda_b.number_format = "$#,##0.00" if clave in claves_usd else "0.00"

    r_cerrado = fila_por_clave.get("pnl_cerrado_sprint_usd")
    r_flotante = fila_por_clave.get("pnl_flotante_vivo_usd")
    r_meta = fila_por_clave.get("meta_semanal_usd")

    if r_cerrado and r_flotante:
        r_neto_dyn = ws4.max_row + 1
        ws4.cell(r_neto_dyn, 1, "pnl_neto_calculado_formula").font = font_data_bold
        ws4.cell(r_neto_dyn, 1).fill = fill_resumen
        ws4.cell(r_neto_dyn, 1).border = border_cell
        c_neto = ws4.cell(r_neto_dyn, 2, f"=B{r_cerrado}+B{r_flotante}")
        c_neto.font = font_data_bold
        c_neto.fill = fill_resumen
        c_neto.border = border_cell
        c_neto.alignment = Alignment(horizontal="right", vertical="center")
        c_neto.number_format = "+$#,##0.00;-$#,##0.00;$0.00"
        ws4.row_dimensions[r_neto_dyn].height = 22

        if r_meta:
            r_avance = ws4.max_row + 1
            ws4.cell(r_avance, 1, "avance_meta_semanal_pct").font = font_data_bold
            ws4.cell(r_avance, 1).fill = fill_resumen
            ws4.cell(r_avance, 1).border = border_cell
            c_av = ws4.cell(r_avance, 2, f"=IF(B{r_meta}>0, B{r_neto_dyn}/B{r_meta}, 0)")
            c_av.font = font_data_bold
            c_av.fill = fill_resumen
            c_av.border = border_cell
            c_av.alignment = Alignment(horizontal="right", vertical="center")
            c_av.number_format = "0.00%"
            ws4.row_dimensions[r_avance].height = 22

    ws4.column_dimensions["A"].width = 34
    ws4.column_dimensions["B"].width = 48

    hist = ((est.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or [])
    _hoja_tabla(
        "5_EJECUCION_PRE_GATILLO",
        f"VIÑETA 5 • HISTORIAL DE CIERRES • {ts_art}",
        ["Hora", "Trader", "Moneda", "Tipo Salida", "Entrada ($)", "Pico ($)", "Max %", "Salida ($)", "Rend %", "PnL ($)", "Detalle"],
        [
            [
                h.get("hora_cierre"), h.get("trader"), h.get("ticker"), h.get("tipo_salida"),
                h.get("precio_entrada"), h.get("pico_subida"), h.get("max_subida_pct"),
                h.get("precio_salida"), h.get("rend_pct"), h.get("pnl_usd"), h.get("detalle"),
            ]
            for h in hist
        ],
        fill_verde,
        formatos_col={5: "precio", 6: "precio", 7: "0.00", 8: "precio", 9: "+0.00;-0.00;0.00", 10: "+$#,##0.00;-$#,##0.00;$0.00"},
    )

    obs = ((est.get("vineta_6_observacion_post_cierre") or {}).get("registros") or [])
    _hoja_tabla(
        "6_OBSERVACION_POST_CIERRE",
        f"VIÑETA 6 • OBSERVACIÓN POST-CIERRE • {ts_art}",
        ["Hora", "Trader", "Moneda", "Entrada ($)", "Cierre ($)", "Rend %", "PnL ($)", "Vivo Post ($)", "Tendencia"],
        [
            [
                o.get("hora_cierre"), o.get("trader"), o.get("ticker"), o.get("precio_entrada"),
                o.get("precio_cierre"), o.get("pct_final"), o.get("ganancia_total_usd"),
                o.get("precio_vivo_post"), o.get("tendencia_post"),
            ]
            for o in obs
        ],
        fill_azul,
        formatos_col={4: "precio", 5: "precio", 6: "+0.00;-0.00;0.00", 7: "+$#,##0.00;-$#,##0.00;$0.00", 8: "precio"},
    )

    bit = ((est.get("vineta_7_bitacora_perdidas_ia") or {}).get("registros") or [])
    _hoja_tabla(
        "7_BITACORA_PERDIDAS_IA",
        f"VIÑETA 7 • BITÁCORA DE PÉRDIDAS Y APRENDIZAJE • {ts_art}",
        ["Hora", "Trader", "Moneda", "Entrada ($)", "Pico ($)", "Corte ($)", "Var %", "PnL ($)", "Aprendizaje"],
        [
            [
                b.get("hora"), b.get("trader"), b.get("ticker"), b.get("precio_entrada"),
                b.get("pico"), b.get("precio_corte"), b.get("var_pct"), b.get("pnl_usd"), b.get("aprendizaje"),
            ]
            for b in bit
        ],
        fill_rojo,
        formatos_col={4: "precio", 5: "precio", 6: "precio", 7: "+0.00;-0.00;0.00", 8: "+$#,##0.00;-$#,##0.00;$0.00"},
    )

    mej = ((est.get("vineta_8_historial_mejoras_ia") or {}).get("registros") or [])
    filas_mej = []
    for m in mej:
        reglas = m.get("reglas_activas")
        if isinstance(reglas, dict):
            reglas_txt = json.dumps(reglas, ensure_ascii=False, indent=2)
        else:
            reglas_txt = str(reglas or "")
        filas_mej.append([m.get("ts_art"), m.get("version"), m.get("mejora_aplicada"), reglas_txt])

    _hoja_tabla(
        "8_HISTORIAL_MEJORAS_IA",
        f"VIÑETA 8 • HISTORIAL DE MEJORAS • {ts_art}",
        ["Fecha", "Versión", "Detalle", "Reglas Activas"],
        filas_mej,
        fill_azul,
    )

    carpeta_xlsx = os.path.dirname(os.path.abspath(ruta_excel))
    if carpeta_xlsx and not os.path.exists(carpeta_xlsx):
        os.makedirs(carpeta_xlsx, exist_ok=True)
    tmp_xlsx = f"{ruta_excel}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp.xlsx"
    try:
        wb.save(tmp_xlsx)
        with open(tmp_xlsx, "r+b") as f_sync:
            f_sync.flush()
            os.fsync(f_sync.fileno())
        os.replace(tmp_xlsx, ruta_excel)
    finally:
        if os.path.exists(tmp_xlsx):
            try:
                os.remove(tmp_xlsx)
            except Exception:
                pass
    return ruta_excel

def enviar_telegram_si_configurado(session: requests.Session, texto_html: str, cfg: ConfiguracionV69, ruta_excel: str = "", incluir_excel: bool = False) -> bool:
    if not cfg.telegram_bot_token or not cfg.telegram_chat_id:
        return False
    try:
        payload = {
            "chat_id": cfg.telegram_chat_id,
            "text": texto_html[:4000],
            "parse_mode": "HTML",
            "disable_web_page_preview": True,
        }
        if cfg.telegram_topic_id > 0:
            payload["message_thread_id"] = cfg.telegram_topic_id
        r = session.post(f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage", json=payload, timeout=10)
        if r.status_code != 200 and cfg.telegram_topic_id > 0 and "thread" in r.text.lower():
            payload.pop("message_thread_id", None)
            r = session.post(f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage", json=payload, timeout=10)
        if r.status_code != 200:
            return False
        if incluir_excel and ruta_excel and os.path.isfile(ruta_excel):
            data_doc = {"chat_id": cfg.telegram_chat_id}
            if "message_thread_id" in payload:
                data_doc["message_thread_id"] = payload["message_thread_id"]
            with open(ruta_excel, "rb") as f_xlsx:
                session.post(
                    f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendDocument",
                    data=data_doc,
                    files={"document": (os.path.basename(ruta_excel), f_xlsx)},
                    timeout=20,
                )
        return True
    except Exception:
        return False


def ejecutar_ciclo_trader_ia(session: requests.Session, cfg: ConfiguracionV69, ciclo: int = 1) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    sem_iso = semana_iso_art(ahora_dt)

    estado_previo = {}
    ruta_previa = buscar_archivo_mas_reciente(cfg.archivo_salida_trader)
    if ruta_previa:
        try:
            with open(ruta_previa, "r", encoding="utf-8") as f:
                d = json.load(f)
                if isinstance(d, dict):
                    estado_previo = d
        except Exception:
            estado_previo = {}

    datos_preexp, origen_preexp = cargar_fuente_en_vivo(cfg.pre_explosion_fuentes, session, "PREEXP")
    datos_matriz, origen_matriz = cargar_fuente_en_vivo(cfg.matriz_central_fuentes, session, "MATRIZ")
    paquete_cadena = recopilar_cadena_espejo(datos_matriz, datos_preexp, cfg)

    habilitados_cadena = set(paquete_cadena.get("habilitados") or [])

    tickers_precio = list(habilitados_cadena)
    for v_key in ("vineta_1_grupo_trader_verde", "vineta_2_grupo_trader_rojo"):
        for tr in ((estado_previo.get(v_key) or {}).get("traders") or []):
            tk = normalizar_ticker(tr.get("ticker"))
            p_ent = a_float(tr.get("precio_entrada"), 0.0)
            est_tr = str(tr.get("estado") or "")
            if tk and p_ent > 0 and est_tr.startswith(("OPERANDO", "ENTRADA_")):
                tickers_precio.append(tk)

    mercado = consultar_espejo_binance_y_velas_5m(
        session=session,
        tickers_precio=tickers_precio,
        tickers_klines_5m=list(habilitados_cadena),
        cfg=cfg,
    )
    mapa_mercado = mercado.get("mapa") or {}
    analisis_5m = mercado.get("analisis_5m") or {}

    def _enriquecer(lista_raw: list) -> list:
        res = []
        for item in lista_raw:
            tk = item["ticker"]
            m = mapa_mercado.get(tk) or {}
            p = a_float(m.get("precio"), a_float(item.get("precio_ref"), 0.0))
            if p <= 0:
                continue
            a5 = analisis_5m.get(tk) or {}
            copia = dict(item)
            copia["precio_actual"] = round(p, 8)
            copia["var_24h"] = a_float(m.get("cambio_24h"), 0.0)
            copia["vol_usdt"] = a_float(m.get("vol_usdt"), 0.0)
            copia["estado_grafico"] = a5.get("estado_grafico", "COMPRESION")
            copia["alineacion_5m"] = a5.get("alineacion_txt", "—")
            copia["vol_surge_5m"] = a5.get("vol_surge_5m", 1.0)
            copia["rsi_5m"] = a5.get("rsi_5m", 50.0)
            copia["origen_jefe"] = f"[{item['origen_jefe']}] {item['senales_cadena']}"
            res.append(copia)
        return res

    rojas_cadena = _enriquecer(paquete_cadena.get("rojas") or [])
    verdes_cadena = _enriquecer(paquete_cadena.get("verdes") or [])

    prev_v4 = (estado_previo.get("vineta_4_aprendizaje_y_calculadora") or {})
    aprendizaje = dict(prev_v4.get("aprendizaje") or {})
    aprendizaje.update({
        "version_activa": VERSION_BOT,
        "semana_activa": sem_iso,
        "perfil_disparo": cfg.perfil_disparo,
        "min_alineacion_5m": cfg.min_alineacion_5m,
        "min_vol_surge_5m": cfg.min_vol_surge_5m,
        "rsi_max_ignicion_5m": cfg.rsi_max_ignicion_5m,
        "stop_perdida_max_pct": cfg.stop_perdida_max_pct,
        "retroceso_pico_salida_pct": cfg.retroceso_pico_salida_pct,
        "firma_cadena_sincronizada": paquete_cadena.get("firma_cadena", ""),
    })
    aprendizaje.setdefault("trades_cerrados", 0)
    aprendizaje.setdefault("ganadoras", 0)
    aprendizaje.setdefault("perdedoras", 0)
    aprendizaje.setdefault("pnl_cerrado_sprint_usd", 0.0)
    aprendizaje.setdefault("pnl_cerrado_por_trader", {f"TRADER_{g}_{n}": 0.0 for g in ("ROJO", "VERDE") for n in (1, 2, 3)})
    aprendizaje.setdefault("deuda_recuperacion_trader", {f"TRADER_{g}_{n}": 0.0 for g in ("ROJO", "VERDE") for n in (1, 2, 3)})
    aprendizaje.setdefault("aprendizaje_por_moneda", {})
    aprendizaje.setdefault("historial_cierres", [])
    aprendizaje.setdefault("observacion_post_cierre", [])
    aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])

    mejoras = list(aprendizaje.get("historial_mejoras_sistema") or [])
    if not any(m.get("version") == VERSION_BOT for m in mejoras):
        mejoras.insert(0, {
            "ts_art": ts_art,
            "version": VERSION_BOT,
            "mejora_aplicada": "Modo espejo en vivo continuo Pre-Explosión -> Matriz Central -> Trader IA + sincronización de 3_MESA_LIMPIA_JEFE y Cola Cupo (#1-#3) + fórmulas dinámicas en Excel.",
            "reglas_activas": json.dumps({
                "modo_espejo_vivo": True,
                "perfil": cfg.perfil_disparo,
                "min_alin_5m": cfg.min_alineacion_5m,
                "min_vol_5m": cfg.min_vol_surge_5m,
                "rsi_max": cfg.rsi_max_ignicion_5m,
                "retroceso_pico_salida_pct": cfg.retroceso_pico_salida_pct,
                "stop_perdida_max_pct": cfg.stop_perdida_max_pct,
            }, ensure_ascii=False),
        })
    aprendizaje["historial_mejoras_sistema"] = mejoras

    traders_rojos = gestionar_traders_con_cola_y_4_estados(
        ((estado_previo.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []),
        rojas_cadena, mapa_mercado, analisis_5m, aprendizaje, True, ts_art, cfg
    )
    traders_verdes = gestionar_traders_con_cola_y_4_estados(
        ((estado_previo.get("vineta_1_grupo_trader_verde") or {}).get("traders") or []),
        verdes_cadena, mapa_mercado, analisis_5m, aprendizaje, False, ts_art, cfg
    )

    ganadoras_dia = consultar_top_ganadoras_binance_dia(session)
    actualizar_cerebro_ia_aprendiz(aprendizaje, traders_rojos, ganadoras_dia, datos_preexp, ts_art)

    pnl_cerrado = a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0)
    pnl_flotante = round(sum(a_float(t.get("pnl_vivo_usd")) for t in traders_rojos + traders_verdes), 2)
    deuda_total = round(sum(a_float(v) for v in (aprendizaje.get("deuda_recuperacion_trader") or {}).values()), 2)

    estado_nuevo = {
        "bot": "TRADER IA AUTÓNOMO",
        "version": VERSION_BOT,
        "actualizado_art": ts_art,
        "semana": sem_iso,
        "firma_cadena": paquete_cadena.get("firma_cadena", ""),
        "fuentes_vivo": {
            "pre_explosion": origen_preexp,
            "matriz_central": origen_matriz,
            "binance_live_ok": bool(mercado.get("live_ok")),
        },
        "vineta_1_grupo_trader_verde": {"traders_count": cfg.traders_por_grupo, "traders": traders_verdes},
        "vineta_2_grupo_trader_rojo": {"traders_count": cfg.traders_por_grupo, "traders": traders_rojos},
        "vineta_3_mesa_limpia_jefe": {
            "rojas": [
                {
                    "ticker": c["ticker"],
                    "estado_grafico": c.get("estado_grafico"),
                    "alineacion_5m": c.get("alineacion_5m"),
                    "vol_surge_5m": c.get("vol_surge_5m"),
                    "rsi_5m": c.get("rsi_5m"),
                    "precio_ref": c["precio_actual"],
                    "var_24h": c["var_24h"],
                    "motivo_jefe": c["origen_jefe"],
                }
                for c in rojas_cadena
            ],
            "verdes": verdes_cadena,
        },
        "vineta_4_aprendizaje_y_calculadora": {
            "aprendizaje": aprendizaje,
            "calculadora_meta": {
                "perfil_disparo": cfg.perfil_disparo,
                "gatillo_5m": f"Alin >= {cfg.min_alineacion_5m}/4 + Vol5m >= {cfg.min_vol_surge_5m}x + RSI <= {cfg.rsi_max_ignicion_5m}",
                "regla_salida": f"Sin techo subida | Salida -{cfg.retroceso_pico_salida_pct:.2f}% pico | Pérdida máx <= -{cfg.stop_perdida_max_pct:.1f}%",
                "capital_base_usd": cfg.capital_base_usd,
                "capital_por_trader_usd": cfg.asignacion_usd_default,
                "meta_semanal_usd": cfg.meta_semanal_usd,
                "pnl_cerrado_sprint_usd": pnl_cerrado,
                "pnl_flotante_vivo_usd": pnl_flotante,
                "pnl_neto_semana_usd": round(pnl_cerrado + pnl_flotante, 2),
                "deuda_recuperacion_activa_usd": deuda_total,
            },
        },
        "vineta_5_ejecucion_pre_gatillo_y_ganancias": {"historial_cierres": aprendizaje.get("historial_cierres") or []},
        "vineta_6_observacion_post_cierre": {"registros": aprendizaje.get("observacion_post_cierre") or []},
        "vineta_7_bitacora_perdidas_ia": {"registros": aprendizaje.get("bitacora_perdidas_y_acciones") or []},
        "vineta_8_historial_mejoras_ia": {"registros": aprendizaje.get("historial_mejoras_sistema") or []},
    }

    escribir_json_atomico(cfg.archivo_salida_trader, estado_nuevo)
    generar_excel_8_pestanas(estado_nuevo, cfg.archivo_excel_registro)

    resumen_html = construir_resumen_ejecutivo_html(estado_nuevo, cfg)
    escribir_texto_atomico(cfg.archivo_reporte_txt, resumen_html + "\n")

    if cfg.enviar_telegram_cada_ciclo:
        enviar_telegram_si_configurado(session, resumen_html, cfg, cfg.archivo_excel_registro, cfg.enviar_excel_telegram)

    return estado_nuevo


def main():
    cfg = ConfiguracionV69()
    modo_continuo = a_bool(os.getenv("TRADER_CONTINUO") or os.getenv("MODO_CONTINUO_VIVO"), True)
    max_ciclos = int(float(os.getenv("TRADER_MAX_CICLOS") or 0))
    modo_rapido = a_bool(os.getenv("MODO_RAPIDO_2M"), False)

    if os.getenv("DURACION_RAPIDA_SEGUNDOS") not in (None, ""):
        duracion_max_s = max(0.0, float(os.getenv("DURACION_RAPIDA_SEGUNDOS") or 0.0))
    else:
        duracion_max_s = 120.0 if modo_rapido else 0.0

    inicio_mono = time.monotonic()
    session = requests.Session()
    session.headers.update({"User-Agent": f"TraderIA/{VERSION_BOT}"})

    ciclo = 0
    ultimo_estado = None
    print(
        f"🟢 Iniciando {VERSION_BOT} | ModoEspejoContinuo={modo_continuo} | "
        f"Poll={cfg.poll_vivo_segundos}s | DuracionMax={duracion_max_s:.0f}s",
        flush=True,
    )
    while True:
        ciclo += 1
        t0 = time.monotonic()
        try:
            est = ejecutar_ciclo_trader_ia(session, cfg, ciclo=ciclo)
            ultimo_estado = est
            rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
            det = " | ".join(f"{t['trader']}:{t['ticker']}[{t['estado_grafico']}]" for t in rojas)
            fuentes = est.get("fuentes_vivo") or {}
            print(
                f"[{est['actualizado_art']}] Ciclo #{ciclo} | PreExp={fuentes.get('pre_explosion')} | "
                f"Matriz={fuentes.get('matriz_central')} | {det}",
                flush=True,
            )
        except Exception as e:
            print(f"⚠️ Error en ciclo #{ciclo}: {e}", flush=True)

        transcurrido = time.monotonic() - inicio_mono
        if (
            not modo_continuo
            or (max_ciclos > 0 and ciclo >= max_ciclos)
            or (duracion_max_s > 0 and transcurrido >= duracion_max_s)
        ):
            if duracion_max_s > 0 and transcurrido >= duracion_max_s:
                print(f"⏱️ Ejecución temporizada completada ({transcurrido:.1f}s / {duracion_max_s:.0f}s).", flush=True)
            break

        restante = max(0.2, cfg.poll_vivo_segundos - (time.monotonic() - t0))
        if duracion_max_s > 0:
            restante_rapida = max(0.0, duracion_max_s - (time.monotonic() - inicio_mono))
            if restante_rapida <= 0:
                break
            restante = min(restante, restante_rapida)
        time.sleep(restante)

    if ultimo_estado is not None and not cfg.enviar_telegram_cada_ciclo:
        resumen_final = construir_resumen_ejecutivo_html(ultimo_estado, cfg)
        tg_ok = enviar_telegram_si_configurado(
            session,
            resumen_final,
            cfg,
            ruta_excel=cfg.archivo_excel_registro,
            incluir_excel=cfg.enviar_excel_telegram,
        )
        print(f"📨 Reporte final Telegram: {'OK' if tg_ok else 'NO_ENVIADO'}", flush=True)


if __name__ == "__main__":
    main()
