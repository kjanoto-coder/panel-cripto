#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA • CARRIL LENTO (ACUMULACIÓN SWING • "HASTA QUE SUBA") V1.4
===================================================================
Mejoras V1.4 sobre V1.3:
1. Prioriza `data-api.binance.vision` para evitar bloqueos/timeouts en GitHub Actions.
2. Lee también `.xlsx` (`1_POOL_VERDE_ACUMULATIVO` y `5E_TESOROS_CICLO_COMPLETO`) como respaldo directo.
3. Incorpora filtro opcional de piso silencioso 15m (`rango_15m <= 1.10%` y `spread_MA(7/25/99) <= 2.50%`).
4. Prioriza monedas maduras (`apariciones >= 15` días) en el ranking de compra.
5. Stop estructural configurable (`5.0%` default, editable por `INVALIDACION_SOPORTE_PCT`).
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
import subprocess
from dataclasses import dataclass, field
from datetime import datetime, timezone, timedelta

for mod, pkg in [("requests", "requests"), ("openpyxl", "openpyxl")]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TZ_ART = timezone(timedelta(hours=-3))
VERSION_BOT = "V1.4-CARRIL-LENTO-PISO-15M"

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD",
}

BINANCE_BASE_URLS = [
    "https://data-api.binance.vision",
    "https://api-gcp.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api.binance.com",
]


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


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
    if os.path.isfile(patron_o_nombre):
        return os.path.abspath(patron_o_nombre)
    base, ext = os.path.splitext(os.path.basename(patron_o_nombre))
    candidatos = []
    for pat in (patron_o_nombre, f"**/{patron_o_nombre}", f"**/{base}*{ext}" if ext else f"**/{base}*"):
        for p in glob.glob(pat, recursive=True):
            if os.path.isfile(p) and not os.path.basename(p).startswith("~$") and ".tmp" not in os.path.basename(p):
                candidatos.append(os.path.abspath(p))
    if not candidatos:
        return ""
    candidatos.sort(key=lambda p: -os.path.getmtime(p))
    return candidatos[0]


@dataclass
class ConfiguracionCarrilLento:
    fuentes_boveda: list = field(default_factory=lambda: [
        p.strip() for p in (
            os.getenv("FUENTES_BOVEDA_LENTO")
            or "pase_trader_ia.json,estado_matriz_central.json,historial_pool_verde.json,historial_maestro_blindado.json,MATRIZ_CENTRAL_MAESTRA.xlsx,AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx"
        ).split(",") if p.strip()
    ])

    archivo_estado_lento: str = field(default_factory=lambda: (os.getenv("ARCHIVO_ESTADO_LENTO") or "estado_trader_lento.json").strip())
    archivo_estado_rapido: str = field(default_factory=lambda: (os.getenv("ARCHIVO_SALIDA_TRADER") or "estado_trader_ia_autonomo.json").strip())
    archivo_reporte_lento: str = field(default_factory=lambda: (os.getenv("ARCHIVO_REPORTE_LENTO") or "reporte_trader_lento.txt").strip())
    archivo_excel_maestro: str = field(default_factory=lambda: (
        os.getenv("ARCHIVO_EXCEL_MAESTRO")
        or os.getenv("ARCHIVO_EXCEL_LENTO")
        or "REGISTRO_TRADER_IA_MAESTRO.xlsx"
    ).strip())

    capital_lento_usd: float = field(default_factory=lambda: float(os.getenv("CAPITAL_LENTO_USD") or 1700.0))
    cupos_lentos: int = field(default_factory=lambda: int(float(os.getenv("CUPOS_LENTOS") or 5)))
    meta_mensual_lenta_usd: float = field(default_factory=lambda: float(os.getenv("META_MENSUAL_LENTA_USD") or 600.0))

    comision_ida_vuelta_pct: float = field(default_factory=lambda: float(os.getenv("COMISION_IDA_VUELTA_PCT") or 0.20))
    max_distancia_piso_entrada_pct: float = field(default_factory=lambda: float(os.getenv("MAX_DISTANCIA_PISO_ENTRADA_PCT") or 4.5))
    min_apariciones_boveda: int = field(default_factory=lambda: int(float(os.getenv("MIN_APARICIONES_BOVEDA") or 1)))
    dias_madurez_prioridad: int = field(default_factory=lambda: int(float(os.getenv("DIAS_MADUREZ_PRIORIDAD") or 15)))
    max_bb_1h_acumulacion_pct: float = field(default_factory=lambda: float(os.getenv("MAX_BB_1H_ACUMULACION_PCT") or 6.5))

    # V1.4: Firma del piso silencioso en 15m
    exigir_piso_silencioso_15m: bool = field(default_factory=lambda: a_bool(os.getenv("EXIGIR_PISO_SILENCIOSO_15M"), True))
    max_rango_vela_15m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_RANGO_VELA_15M_PCT") or 1.10))
    max_spread_ma_15m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_SPREAD_MA_15M_PCT") or 2.50))

    # V1.4: Stop estructural por defecto 5.0% (configurable vía env hasta 8.0%)
    invalidacion_soporte_pct: float = field(default_factory=lambda: float(os.getenv("INVALIDACION_SOPORTE_PCT") or 5.0))
    activacion_trailing_swing_pct: float = field(default_factory=lambda: float(os.getenv("ACTIVACION_TRAILING_SWING_PCT") or 15.0))
    objetivo_toma_parcial_pct: float = field(default_factory=lambda: float(os.getenv("OBJETIVO_TOMA_PARCIAL_PCT") or 25.0))
    retroceso_trailing_4h_pct: float = field(default_factory=lambda: float(os.getenv("RETROCESO_TRAILING_4H_PCT") or 4.5))

    telegram_bot_token: str = field(default_factory=lambda: (os.getenv("TELEGRAM_BOT_TOKEN") or "").strip())
    telegram_chat_id: str = field(default_factory=lambda: (os.getenv("TELEGRAM_CHAT_ID") or "").strip())
    telegram_topic_id: int = field(default_factory=lambda: _parsear_topic_id(os.getenv("TELEGRAM_TOPIC_ID") or ""))
    notificar_solo_eventos: bool = field(default_factory=lambda: a_bool(os.getenv("NOTIFICAR_SOLO_EVENTOS"), True))

    @property
    def asignacion_por_cupo_usd(self) -> float:
        return round(self.capital_lento_usd / max(1, self.cupos_lentos), 2)


def _request_json(session: requests.Session, url: str, params: dict = None, timeout: float = 7.0):
    for intento, espera in enumerate((0.3, 0.8, 1.5)):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
        except Exception:
            pass
        if intento < 2:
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


def _sma_ultimo(valores: list, periodo: int) -> float:
    if not valores or len(valores) < periodo:
        return 0.0
    return sum(valores[-periodo:]) / float(periodo)


def _registrar_candidato(
    candidatos_map: dict,
    tk: str,
    apariciones: int,
    p_piso: float,
    p_ref: float,
    bb_1h: float,
    score: float,
    fecha_det: str = "",
    fase: str = "VERDE_ACUMULACION",
) -> None:
    tk = normalizar_ticker(tk)
    if not tk or tk == "BTC":
        return
    p_ref_ok = a_float(p_ref, 0.0)
    p_piso_ok = a_float(p_piso, 0.0)
    if p_piso_ok <= 0:
        p_piso_ok = p_ref_ok
    if p_ref_ok <= 0:
        p_ref_ok = p_piso_ok
    sc = round(max(10.0, min(100.0, a_float(score, 65.0))), 1)
    ap = max(1, int(a_float(apariciones, 1)))
    prev = candidatos_map.get(tk)
    if not prev or sc > prev["score"] or ap > prev["apariciones"]:
        candidatos_map[tk] = {
            "ticker": tk, "symbol": f"{tk}USDT", "fase": fase, "apariciones": ap,
            "precio_piso_boveda": p_piso_ok, "precio_ref": p_ref_ok,
            "bb_1h_pct": a_float(bb_1h, 4.0),
            "fecha_origen": str(fecha_det or ahora_art().strftime("%Y-%m-%d")),
            "score": sc,
        }


def _ingestar_desde_xlsx(ruta_xlsx: str, candidatos_map: dict, cfg: ConfiguracionCarrilLento) -> None:
    """Punto 7: Respaldo directo leyendo hojas verdes/tesoros del Excel."""
    wb = None
    try:
        wb = load_workbook(ruta_xlsx, data_only=True)
        for h_name in ("1_POOL_VERDE_ACUMULATIVO", "5E_TESOROS_CICLO_COMPLETO"):
            if h_name not in wb.sheetnames:
                continue
            ws = wb[h_name]
            header_row, col_map = None, {}
            for r_idx in range(1, min(15, ws.max_row + 1)):
                vals = [str(ws.cell(r_idx, c_idx).value or "").strip() for c_idx in range(1, ws.max_column + 1)]
                if any(v.lower() == "moneda" for v in vals):
                    header_row = r_idx
                    for c_idx, v in enumerate(vals, 1):
                        if v:
                            col_map[v] = c_idx
                    break
            if not header_row:
                continue
            for r_idx in range(header_row + 1, ws.max_row + 1):
                tk = normalizar_ticker(ws.cell(r_idx, col_map["Moneda"]).value if "Moneda" in col_map else None)
                if not tk or tk == "BTC":
                    continue
                row = {k: ws.cell(r_idx, c_idx).value for k, c_idx in col_map.items()}
                p_ref = a_float(row.get("Precio ($)") or row.get("Precio Actual ($)") or row.get("Precio Entrada ($)"), 0.0)
                ap = int(a_float(row.get("Días Pool") or row.get("Días Seguimiento") or row.get("Días"), 1))
                bb_1h = a_float(row.get("BB 1H (%)"), 4.0)
                sc = a_float(row.get("Potencial Subida") or row.get("Prioridad (%)"), 70.0)
                if h_name == "5E_TESOROS_CICLO_COMPLETO":
                    ap = max(ap, cfg.dias_madurez_prioridad)
                    sc = max(sc, 82.0)
                _registrar_candidato(
                    candidatos_map, tk=tk, apariciones=ap, p_piso=p_ref, p_ref=p_ref,
                    bb_1h=bb_1h, score=sc, fase="TESORO_CICLO" if "TESOROS" in h_name else "VERDE_ACUMULACION",
                )
    except Exception:
        return
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def cargar_candidatos_acumulacion(cfg: ConfiguracionCarrilLento) -> list:
    candidatos_map = {}

    for fuente in cfg.fuentes_boveda:
        ruta = buscar_archivo_mas_reciente(fuente)
        if not ruta or not os.path.isfile(ruta):
            continue
        if ruta.lower().endswith(".xlsx"):
            _ingestar_desde_xlsx(ruta, candidatos_map, cfg)
            continue

        try:
            with open(ruta, "r", encoding="utf-8") as fp:
                data = json.load(fp)
        except Exception:
            continue
        if not isinstance(data, dict):
            continue

        for k_list in ("pool_verde_carril_lento", "ordenes_verdes", "carril_lento_verdes", "acumulacion_swing"):
            arr = data.get(k_list)
            if not isinstance(arr, list):
                continue
            for it in arr:
                if not isinstance(it, dict):
                    continue
                tk = normalizar_ticker(it.get("ticker") or it.get("moneda") or it.get("symbol"))
                p_ref = a_float(it.get("precio") or it.get("precio_entrada") or it.get("precio_referencia"), 0.0)
                p_piso = a_float(it.get("limit_2") or it.get("limit_1") or it.get("precio_piso") or p_ref, p_ref)
                ap = int(a_float(it.get("dias_pool") or it.get("apariciones"), 2))
                sc = a_float(
                    it.get("prioridad_pct") or it.get("score") or it.get("potencial_subida") or it.get("score_final"),
                    75.0,
                )
                _registrar_candidato(
                    candidatos_map, tk=tk, apariciones=ap, p_piso=p_piso, p_ref=p_ref,
                    bb_1h=a_float(it.get("bb_1h"), 4.0), score=sc,
                    fecha_det=str(data.get("actualizado_art") or "")[:10], fase="VERDE_ACUMULACION",
                )

        monedas_dict = data.get("monedas")
        if isinstance(monedas_dict, dict):
            for tk_raw, info in monedas_dict.items():
                if not isinstance(info, dict):
                    continue
                tk = normalizar_ticker(tk_raw or info.get("moneda") or info.get("ticker"))
                if not tk or tk == "BTC":
                    continue
                apariciones = int(a_float(info.get("dias_pool") or info.get("apariciones") or info.get("conteo"), 1))
                p_piso = a_float(
                    info.get("precio_piso") or info.get("precio_inicial") or info.get("precio_min")
                    or info.get("ultimo_precio") or info.get("precio"),
                    0.0,
                )
                p_ult = a_float(
                    info.get("ultimo_precio") or info.get("precio_ultimo") or info.get("precio_actual") or info.get("precio"),
                    p_piso,
                )
                bb_1h = a_float(info.get("bb_1h") or info.get("bb_width_1h"), 4.0)
                fase = str(info.get("fase_actual") or info.get("color") or "VERDE").upper()
                fecha_det = str(info.get("primera_vista_art") or info.get("primera_deteccion") or info.get("fecha_inicio") or "")

                if apariciones < cfg.min_apariciones_boveda and "VERDE" not in fase:
                    continue

                base_sc = a_float(info.get("prioridad_pct") or info.get("potencial_subida"), 0.0)
                score = base_sc if base_sc > 0 else min(
                    100.0, 55.0 + apariciones * 5.0 + (10.0 if bb_1h <= cfg.max_bb_1h_acumulacion_pct else 0.0)
                )
                _registrar_candidato(
                    candidatos_map, tk=tk, apariciones=apariciones, p_piso=p_piso, p_ref=p_ult,
                    bb_1h=bb_1h, score=score, fecha_det=fecha_det, fase=fase,
                )

    # Prioriza monedas maduras (15+ días) sin descartar el resto
    lista = sorted(
        candidatos_map.values(),
        key=lambda x: (-int(x["apariciones"] >= cfg.dias_madurez_prioridad), -x["score"], -x["apariciones"], x["ticker"]),
    )
    return lista[:25]


def _evaluar_piso_silencioso_15m(kl_15m: list, cfg: ConfiguracionCarrilLento) -> tuple:
    if not isinstance(kl_15m, list) or len(kl_15m) < 100:
        return False, 99.0, 99.0
    validas = [k for k in kl_15m if isinstance(k, (list, tuple)) and len(k) >= 6]
    if len(validas) < 100:
        return False, 99.0, 99.0
    closes = [a_float(k[4]) for k in validas]
    o_prev, h_prev, l_prev = a_float(validas[-2][1]), a_float(validas[-2][2]), a_float(validas[-2][3])
    rango_pct = round(((h_prev - l_prev) / o_prev) * 100.0, 2) if o_prev > 0 else 99.0
    ma7 = _sma_ultimo(closes[:-1], 7)
    ma25 = _sma_ultimo(closes[:-1], 25)
    ma99 = _sma_ultimo(closes[:-1], 99)
    ma_min, ma_max = min(ma7, ma25, ma99), max(ma7, ma25, ma99)
    spread_ma_pct = round(((ma_max - ma_min) / ma_min) * 100.0, 2) if ma_min > 0 else 99.0
    ok = (rango_pct <= cfg.max_rango_vela_15m_pct) and (spread_ma_pct <= cfg.max_spread_ma_15m_pct)
    return ok, rango_pct, spread_ma_pct


def evaluar_estructura_4h_binance(session: requests.Session, tickers: list, cfg: ConfiguracionCarrilLento) -> dict:
    objetivos = [t for t in dict.fromkeys(normalizar_ticker(x) for x in (tickers or [])) if t]
    if not objetivos:
        return {}

    base_activa = BINANCE_BASE_URLS[0]
    syms_json = json.dumps([f"{t}USDT" for t in objetivos[:30]])
    tickers_raw = None
    for base in BINANCE_BASE_URLS:
        data = _request_json(session, f"{base}/api/v3/ticker/24hr", params={"symbols": syms_json}, timeout=7.0)
        if isinstance(data, list) and data:
            tickers_raw = data
            base_activa = base
            break

    resultado = {}
    for t in (tickers_raw or []):
        if not isinstance(t, dict):
            continue
        tk = normalizar_ticker(t.get("symbol"))
        precio = a_float(t.get("lastPrice"), 0.0)
        if not tk or precio <= 0:
            continue

        kl_4h = _request_json(
            session, f"{base_activa}/api/v3/klines",
            params={"symbol": f"{tk}USDT", "interval": "4h", "limit": 60}, timeout=6.0,
        )
        closes_4h = [a_float(k[4]) for k in (kl_4h or []) if len(k) >= 5]
        lows_4h = [a_float(k[3]) for k in (kl_4h or []) if len(k) >= 5]
        ema25_4h = _ema_serie(closes_4h, 25)[-1] if len(closes_4h) >= 25 else precio
        soporte_4h = min(lows_4h[-18:]) if len(lows_4h) >= 18 else (min(lows_4h) if lows_4h else precio * 0.92)
        piso_4h_ok = (precio >= soporte_4h * 0.985) and (precio <= ema25_4h * 1.08)

        piso_15m_ok, rango_15m, spread_ma = True, 0.0, 0.0
        if cfg.exigir_piso_silencioso_15m:
            kl_15m = _request_json(
                session, f"{base_activa}/api/v3/klines",
                params={"symbol": f"{tk}USDT", "interval": "15m", "limit": 102}, timeout=6.0,
            )
            piso_15m_ok, rango_15m, spread_ma = _evaluar_piso_silencioso_15m(kl_15m, cfg)

        resultado[tk] = {
            "ticker": tk, "precio": precio,
            "cambio_24h": round(a_float(t.get("priceChangePercent"), 0.0), 2),
            "ema25_4h": round(ema25_4h, 8), "soporte_4h": round(soporte_4h, 8),
            "piso_15m_ok": piso_15m_ok, "rango_15m_pct": rango_15m, "spread_ma_15m_pct": spread_ma,
            "zona_acumulacion_valida": piso_4h_ok and (piso_15m_ok if cfg.exigir_piso_silencioso_15m else True),
        }
    return resultado


def gestionar_cupos_carril_lento(
    cupos_previos: list, candidatos_boveda: list, mercado_4h: dict,
    historial_cierres: list, stats: dict, ts_art: str, cfg: ConfiguracionCarrilLento,
) -> tuple:
    prev_por_id = {str(c.get("trader")): c for c in (cupos_previos or []) if isinstance(c, dict) and c.get("trader")}
    en_uso = set()
    cupos_salida = [None] * cfg.cupos_lentos
    eventos_importantes = []

    for i in range(cfg.cupos_lentos):
        tid = f"TRADER_LENTO_{i + 1}"
        prev = prev_por_id.get(tid) or {}
        tk = normalizar_ticker(prev.get("ticker"))
        p_ent = a_float(prev.get("precio_entrada"), 0.0)
        fraccion = a_float(prev.get("fraccion_viva"), 1.0 if (tk and p_ent > 0) else 0.0)
        est = str(prev.get("estado") or "")

        if not (tk and p_ent > 0 and fraccion > 0.05 and est.startswith("ACUMULANDO")):
            continue

        m = mercado_4h.get(tk) or {}
        p_act = a_float(m.get("precio"), a_float(prev.get("precio_actual"), p_ent))
        pico = max(a_float(prev.get("pico_subida"), p_ent), p_act, p_ent)
        asig_usd = a_float(prev.get("asignacion_usd"), cfg.asignacion_por_cupo_usd)
        toma_parcial_hecha = bool(prev.get("toma_parcial_hecha", False))
        dias_hold = int(a_float(prev.get("dias_en_cartera"), 0))
        fecha_ent = str(prev.get("fecha_entrada") or ts_art)

        try:
            dt_ini = datetime.strptime(fecha_ent[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=TZ_ART)
            dias_hold = max(0, (ahora_art() - dt_ini).days)
        except Exception:
            pass

        rend_bruto_pct = ((p_act - p_ent) / p_ent) * 100.0
        rend_neto_pct = rend_bruto_pct - cfg.comision_ida_vuelta_pct
        max_subida_pct = ((pico - p_ent) / p_ent) * 100.0
        retroceso_pico_pct = ((pico - p_act) / pico) * 100.0 if pico > 0 else 0.0

        if rend_bruto_pct <= -cfg.invalidacion_soporte_pct:
            pnl_op = round((asig_usd * fraccion) * (rend_neto_pct / 100.0), 2)
            stats["pnl_cerrado_usd"] = round(a_float(stats.get("pnl_cerrado_usd"), 0.0) + pnl_op, 2)
            stats["cerradas"] = int(a_float(stats.get("cerradas"), 0)) + 1
            eventos_importantes.append(
                f"🛑 {tid} cerró {tk} por pérdida de soporte estructural ({rend_neto_pct:+.2f}% | {pnl_op:+.2f} USD)"
            )
            historial_cierres.insert(0, {
                "hora_cierre": ts_art, "trader": tid, "ticker": tk, "tipo_salida": "INVALIDACION_SOPORTE_1D",
                "precio_entrada": p_ent, "pico_subida": pico, "precio_salida": p_act,
                "rend_pct": round(rend_neto_pct, 2), "pnl_usd": pnl_op, "dias_hold": dias_hold,
            })
            continue

        if not toma_parcial_hecha and rend_neto_pct >= cfg.objetivo_toma_parcial_pct and fraccion > 0.6:
            mitad = round(fraccion * 0.5, 2)
            pnl_parcial = round((asig_usd * mitad) * (rend_neto_pct / 100.0), 2)
            stats["pnl_cerrado_usd"] = round(a_float(stats.get("pnl_cerrado_usd"), 0.0) + pnl_parcial, 2)
            fraccion = round(fraccion - mitad, 2)
            toma_parcial_hecha = True
            eventos_importantes.append(
                f"💰 {tid} cobró 50% parcial en {tk} al +{rend_neto_pct:.2f}% ({pnl_parcial:+.2f} USD) • Resto corre libre"
            )
            historial_cierres.insert(0, {
                "hora_cierre": ts_art, "trader": tid, "ticker": tk, "tipo_salida": "TOMA_PARCIAL_50PCT",
                "precio_entrada": p_ent, "pico_subida": pico, "precio_salida": p_act,
                "rend_pct": round(rend_neto_pct, 2), "pnl_usd": pnl_parcial, "dias_hold": dias_hold,
            })

        if max_subida_pct >= cfg.activacion_trailing_swing_pct and retroceso_pico_pct >= cfg.retroceso_trailing_4h_pct:
            pnl_op = round((asig_usd * fraccion) * (rend_neto_pct / 100.0), 2)
            stats["pnl_cerrado_usd"] = round(a_float(stats.get("pnl_cerrado_usd"), 0.0) + pnl_op, 2)
            stats["cerradas"] = int(a_float(stats.get("cerradas"), 0)) + 1
            eventos_importantes.append(
                f"🏆 {tid} cerró {tk} en Trailing Swing 4H: tocó +{max_subida_pct:.2f}% -> Cierra +{rend_neto_pct:.2f}% ({pnl_op:+.2f} USD en {dias_hold}d)"
            )
            historial_cierres.insert(0, {
                "hora_cierre": ts_art, "trader": tid, "ticker": tk, "tipo_salida": "TRAILING_SWING_4H",
                "precio_entrada": p_ent, "pico_subida": pico, "precio_salida": p_act,
                "rend_pct": round(rend_neto_pct, 2), "pnl_usd": pnl_op, "dias_hold": dias_hold,
            })
            continue

        en_uso.add(tk)
        stop_est = (
            round(pico * (1.0 - cfg.retroceso_trailing_4h_pct / 100.0), 8)
            if max_subida_pct >= cfg.activacion_trailing_swing_pct
            else round(p_ent * (1.0 - cfg.invalidacion_soporte_pct / 100.0), 8)
        )
        pnl_vivo = round((asig_usd * fraccion) * (rend_neto_pct / 100.0), 2)
        fase_hold = (
            f"TRAILING SWING 4H (+{max_subida_pct:.1f}% pico)"
            if max_subida_pct >= cfg.activacion_trailing_swing_pct
            else f"SOSTENIENDO HASTA QUE SUBA ({dias_hold}d)"
        )

        cupos_salida[i] = {
            "trader": tid, "estado": f"ACUMULANDO ({fase_hold})", "ticker": tk, "symbol": f"{tk}USDT",
            "fraccion_viva": fraccion, "toma_parcial_hecha": toma_parcial_hecha,
            "fecha_entrada": fecha_ent, "dias_en_cartera": dias_hold,
            "precio_entrada": p_ent, "pico_subida": pico, "max_subida_pct": round(max_subida_pct, 2),
            "precio_actual": p_act, "rend_neto_pct": round(rend_neto_pct, 2),
            "stop_estructural": stop_est, "asignacion_usd": asig_usd, "pnl_vivo_usd": pnl_vivo,
        }

    for i in range(cfg.cupos_lentos):
        if cupos_salida[i] is not None:
            continue
        tid = f"TRADER_LENTO_{i + 1}"
        comprada = None

        for cand in candidatos_boveda:
            tk = cand["ticker"]
            if tk in en_uso:
                continue
            m = mercado_4h.get(tk) or {}
            p_act = a_float(m.get("precio"), 0.0)
            if p_act <= 0 or not m.get("zona_acumulacion_valida"):
                continue
            p_piso = a_float(cand.get("precio_piso_boveda"), p_act)
            dist_piso_pct = ((p_act - p_piso) / p_piso) * 100.0 if p_piso > 0 else 0.0
            if dist_piso_pct <= cfg.max_distancia_piso_entrada_pct:
                comprada = (cand, m, p_act)
                break

        if comprada:
            cand, m, p_ent = comprada
            tk = cand["ticker"]
            en_uso.add(tk)
            asig_usd = cfg.asignacion_por_cupo_usd
            pnl_ini = round(asig_usd * (-cfg.comision_ida_vuelta_pct / 100.0), 2)
            tag_p15 = f" | P15m R:{m['rango_15m_pct']:.2f}% MA:{m['spread_ma_15m_pct']:.2f}%" if cfg.exigir_piso_silencioso_15m else ""
            eventos_importantes.append(
                f"🐢 {tid} compró piso de acumulación en {tk} @ {fmt_precio(p_ent)} (Bóveda: {cand['apariciones']}d{tag_p15})"
            )
            cupos_salida[i] = {
                "trader": tid, "estado": "ACUMULANDO (COMPRA EN PISO • HASTA QUE SUBA)",
                "ticker": tk, "symbol": f"{tk}USDT", "fraccion_viva": 1.0, "toma_parcial_hecha": False,
                "fecha_entrada": ts_art, "dias_en_cartera": 0, "precio_entrada": p_ent,
                "pico_subida": p_ent, "max_subida_pct": 0.0, "precio_actual": p_ent,
                "rend_neto_pct": round(-cfg.comision_ida_vuelta_pct, 2),
                "stop_estructural": round(p_ent * (1.0 - cfg.invalidacion_soporte_pct / 100.0), 8),
                "asignacion_usd": asig_usd, "pnl_vivo_usd": pnl_ini,
            }
        else:
            cupos_salida[i] = {
                "trader": tid, "estado": "ESPERANDO_PISO_BOVEDA", "ticker": "—", "symbol": "—",
                "fraccion_viva": 0.0, "toma_parcial_hecha": False, "fecha_entrada": "", "dias_en_cartera": 0,
                "precio_entrada": 0.0, "pico_subida": 0.0, "max_subida_pct": 0.0, "precio_actual": 0.0,
                "rend_neto_pct": 0.0, "stop_estructural": 0.0,
                "asignacion_usd": cfg.asignacion_por_cupo_usd, "pnl_vivo_usd": 0.0,
            }

    return cupos_salida, eventos_importantes


def construir_reporte_lento_html(est: dict, cfg: ConfiguracionCarrilLento) -> str:
    ts_art = html.escape(str((est or {}).get("actualizado_art") or ""))
    stats = (est or {}).get("estadisticas") or {}
    cupos = (est or {}).get("cupos_acumulacion") or []
    eventos = (est or {}).get("eventos_ciclo") or []

    pnl_cerrado = a_float(stats.get("pnl_cerrado_usd"), 0.0)
    pnl_vivo = round(sum(a_float((c or {}).get("pnl_vivo_usd"), 0.0) for c in cupos), 2)
    total_lento = round(pnl_cerrado + pnl_vivo, 2)

    lines = [
        f"🐢 <b>TRADER IA • CARRIL LENTO {html.escape(VERSION_BOT)}</b> • <code>{ts_art}</code>",
        "",
        "<blockquote>"
        f"💼 <b>BILLETERA LENTA: ${cfg.capital_lento_usd:,.0f} USD</b> ({cfg.cupos_lentos} cupos de ${cfg.asignacion_por_cupo_usd:,.0f})\n"
        f"💰 <b>RESULTADO NETO LENTO: {total_lento:+.2f} USD</b> (Cobrado: {pnl_cerrado:+.2f}$ | Cartera: {pnl_vivo:+.2f}$)\n"
        f"🎯 <b>ESTRATEGIA:</b> Piso 4H{' + 15m' if cfg.exigir_piso_silencioso_15m else ''} • Stop -{cfg.invalidacion_soporte_pct:.1f}% • TP50% +{cfg.objetivo_toma_parcial_pct:.0f}% / Trail -{cfg.retroceso_trailing_4h_pct:.1f}%"
        "</blockquote>",
    ]

    if eventos:
        lines.append("")
        lines.append("🔔 <b>NOVEDADES DEL CICLO:</b>")
        for ev in eventos:
            lines.append(f"• {html.escape(str(ev))}")

    lines.append("")
    lines.append("📦 <b>CARTERA DE MADURACIÓN (HASTA QUE SUBA):</b>")
    for c in cupos:
        c = c or {}
        tid = html.escape(str(c.get("trader") or ""))
        tk = html.escape(str(c.get("ticker") or "—"))
        if tk != "—" and a_float(c.get("precio_entrada"), 0.0) > 0:
            p_ent = fmt_precio(c.get("precio_entrada"))
            p_act = fmt_precio(c.get("precio_actual"))
            rend = a_float(c.get("rend_neto_pct"), 0.0)
            dias = int(a_float(c.get("dias_en_cartera"), 0))
            pnl_v = a_float(c.get("pnl_vivo_usd"), 0.0)
            icono = "🟢" if rend >= 0 else "🟡"
            lines.append(
                f"{icono} <b>{tid}</b>: <code>{tk}</code> ({dias}d) | Ent <code>{p_ent}</code> → Act <code>{p_act}</code> | "
                f"Neto <b>{rend:+.2f}%</b> (<b>{pnl_v:+.2f} USD</b>)"
            )
        else:
            lines.append(f"⚪ <b>{tid}</b>: Esperando apoyo limpio en piso Bóveda")

    return "\n".join(lines)


def generar_excel_respaldo_lento(est: dict, est_rapido: dict, ruta_excel: str) -> str:
    wb = Workbook()
    wb.remove(wb.active)
    ts_art = str((est or {}).get("actualizado_art") or ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"))

    font_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")
    fill_banner = PatternFill(fill_type="solid", start_color="FF064E3B", end_color="FF064E3B")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    fill_header = PatternFill(fill_type="solid", start_color="FF065F46", end_color="FF065F46")
    font_data = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
    fill_verde = PatternFill(fill_type="solid", start_color="FFDCFCE7", end_color="FFDCFCE7")
    fill_azul = PatternFill(fill_type="solid", start_color="FFE0F2FE", end_color="FFE0F2FE")
    thin_side = Side(style="thin", color="FFCBD5E1")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def _hoja(nombre: str, banner: str, headers: list, filas: list, fill_row=fill_verde):
        ws = wb.create_sheet(nombre)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        c = ws.cell(1, 1, banner)
        c.font = font_banner
        c.fill = fill_banner
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for idx, h in enumerate(headers, 1):
            ch = ws.cell(3, idx, h)
            ch.font = font_header
            ch.fill = fill_header
            ch.alignment = Alignment(horizontal="center", vertical="center")
            ch.border = border_cell
        for r_idx, fila in enumerate(filas or [["Sin registros"] + [""] * (len(headers) - 1)], 4):
            for c_idx in range(1, len(headers) + 1):
                cc = ws.cell(r_idx, c_idx, fila[c_idx - 1] if c_idx - 1 < len(fila) else "")
                cc.font = font_data
                cc.fill = fill_row
                cc.border = border_cell
        for i in range(1, len(headers) + 1):
            ws.column_dimensions[ws.cell(3, i).column_letter].width = 22

    stats_l = (est or {}).get("estadisticas") or {}
    cupos_l = [c for c in ((est or {}).get("cupos_acumulacion") or []) if isinstance(c, dict)]
    pnl_cerr_l = a_float(stats_l.get("pnl_cerrado_usd"), 0.0)
    pnl_vivo_l = round(sum(a_float(c.get("pnl_vivo_usd"), 0.0) for c in cupos_l), 2)

    est_rapido = est_rapido if isinstance(est_rapido, dict) else {}
    v4 = est_rapido.get("vineta_4_aprendizaje_y_calculadora") if isinstance(est_rapido.get("vineta_4_aprendizaje_y_calculadora"), dict) else {}
    apr_r = v4.get("aprendizaje") if isinstance(v4.get("aprendizaje"), dict) else {}
    calc_r = v4.get("calculadora_meta") if isinstance(v4.get("calculadora_meta"), dict) else {}
    stats_r = est_rapido.get("estadisticas") if isinstance(est_rapido.get("estadisticas"), dict) else {}
    v2 = est_rapido.get("vineta_2_grupo_trader_rojo") if isinstance(est_rapido.get("vineta_2_grupo_trader_rojo"), dict) else {}
    cupos_r = [
        c for c in (est_rapido.get("cupos_operativos") or est_rapido.get("cupos") or v2.get("traders") or [])
        if isinstance(c, dict)
    ]
    cap_r = a_float(calc_r.get("capital_rapido_usd") or est_rapido.get("capital_usd"), 1800.0)
    pnl_cerr_r = a_float(apr_r.get("pnl_cerrado_sprint_usd") or stats_r.get("pnl_cerrado_usd"), 0.0)
    cerradas_r = int(a_float(apr_r.get("trades_cerrados") or stats_r.get("cerradas"), 0))
    pnl_vivo_r = round(sum(a_float(c.get("pnl_vivo_usd"), 0.0) for c in cupos_r), 2)

    _hoja(
        "0_RESUMEN_CONSOLIDADO",
        f"REGISTRO MAESTRO UNIFICADO • CARRIL LENTO + CARRIL RÁPIDO • {ts_art}",
        ["Carril", "Capital ($)", "PnL Cerrado ($)", "PnL Vivo ($)", "PnL Neto Total ($)", "Operaciones Cerradas"],
        [
            ["CARRIL LENTO (SWING)", a_float((est or {}).get("capital_lento_usd"), 1700.0), pnl_cerr_l, pnl_vivo_l, round(pnl_cerr_l + pnl_vivo_l, 2), int(a_float(stats_l.get("cerradas"), 0))],
            ["CARRIL RÁPIDO (INTRADÍA)", cap_r, pnl_cerr_r, pnl_vivo_r, round(pnl_cerr_r + pnl_vivo_r, 2), cerradas_r],
            ["TOTAL CONSOLIDADO", round(a_float((est or {}).get("capital_lento_usd"), 1700.0) + cap_r, 2), round(pnl_cerr_l + pnl_cerr_r, 2), round(pnl_vivo_l + pnl_vivo_r, 2), round(pnl_cerr_l + pnl_vivo_l + pnl_cerr_r + pnl_vivo_r, 2), int(a_float(stats_l.get("cerradas"), 0)) + cerradas_r],
        ],
        fill_verde,
    )
    _hoja(
        "1_CARTERA_CARRIL_LENTO",
        f"CARRIL LENTO • ACUMULACIÓN SWING HASTA QUE SUBA • {ts_art}",
        ["Cupo", "Estado", "Moneda", "Días", "Fracción", "Entrada ($)", "Pico ($)", "Actual ($)", "Rend Neto %", "PnL Vivo ($)", "Stop Estructural ($)"],
        [[c.get("trader"), c.get("estado"), c.get("ticker"), c.get("dias_en_cartera"), c.get("fraccion_viva"), c.get("precio_entrada"), c.get("pico_subida"), c.get("precio_actual"), c.get("rend_neto_pct"), c.get("pnl_vivo_usd"), c.get("stop_estructural")] for c in cupos_l],
        fill_verde,
    )
    _hoja(
        "2_CARTERA_CARRIL_RAPIDO",
        f"CARRIL RÁPIDO • OPERATIVA ACTIVA • {ts_art}",
        ["Cupo", "Estado", "Moneda", "Entrada ($)", "Actual ($)", "Rend Neto %", "PnL Vivo ($)"],
        [[c.get("trader") or c.get("cupo"), c.get("estado"), c.get("ticker") or c.get("moneda"), c.get("precio_entrada"), c.get("precio_actual"), c.get("rend_neto_pct") if c.get("rend_neto_pct") is not None else c.get("rend_actual_pct"), c.get("pnl_vivo_usd")] for c in cupos_r],
        fill_azul,
    )
    _hoja(
        "3_CIERRES_CARRIL_LENTO",
        f"HISTORIAL DE CIERRES • CARRIL LENTO • {ts_art}",
        ["Hora Cierre", "Cupo", "Moneda", "Tipo Salida", "Entrada ($)", "Pico ($)", "Salida ($)", "Rend %", "PnL ($)", "Días"],
        [[h.get("hora_cierre"), h.get("trader"), h.get("ticker"), h.get("tipo_salida"), h.get("precio_entrada"), h.get("pico_subida"), h.get("precio_salida"), h.get("rend_pct"), h.get("pnl_usd"), h.get("dias_hold")] for h in ((est or {}).get("historial_cierres") or []) if isinstance(h, dict)],
        fill_verde,
    )

    tmp_xlsx = f"{ruta_excel}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp.xlsx"
    try:
        wb.save(tmp_xlsx)
        os.replace(tmp_xlsx, ruta_excel)
    finally:
        if os.path.exists(tmp_xlsx):
            try:
                os.remove(tmp_xlsx)
            except Exception:
                pass
    return ruta_excel


def construir_excel_salida(est_lento: dict, cfg: ConfiguracionCarrilLento) -> str:
    est_rapido = {}
    ruta_rap = buscar_archivo_mas_reciente(cfg.archivo_estado_rapido) or cfg.archivo_estado_rapido
    if ruta_rap and os.path.isfile(ruta_rap):
        try:
            with open(ruta_rap, "r", encoding="utf-8") as f:
                d_rap = json.load(f)
                if isinstance(d_rap, dict):
                    est_rapido = d_rap
        except Exception:
            est_rapido = {}

    for mod_name in ("constructor_excel_unificado_v2", "constructor_excel_unificado"):
        try:
            mod = __import__(mod_name)
            fn = getattr(mod, "generar_excel_maestro_unificado", None)
            if not callable(fn):
                continue
            try:
                return fn(
                    ruta_estado_rapido=ruta_rap,
                    ruta_estado_lento=cfg.archivo_estado_lento,
                    ruta_excel_salida=cfg.archivo_excel_maestro,
                    estado_lento_override=est_lento,
                    estado_rapido_override=est_rapido if est_rapido else None,
                )
            except TypeError:
                return fn(
                    ruta_estado_rapido=ruta_rap,
                    ruta_estado_lento=cfg.archivo_estado_lento,
                    ruta_excel_salida=cfg.archivo_excel_maestro,
                    estado_lento_override=est_lento,
                )
        except ImportError:
            continue
        except Exception as e:
            print(f"⚠️ Error al invocar {mod_name}: {e}", flush=True)

    return generar_excel_respaldo_lento(est_lento, est_rapido, cfg.archivo_excel_maestro)


def escribir_json_atomico(ruta: str, payload: dict) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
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


def _post_tg_con_429(session: requests.Session, url: str, **kwargs):
    for intento in range(4):
        r = session.post(url, **kwargs)
        if r.status_code == 429 and intento < 3:
            espera = 15
            try:
                ra = r.json().get("parameters", {}).get("retry_after")
                if ra is not None:
                    espera = max(2, int(ra)) + 2
            except Exception:
                pass
            time.sleep(espera)
            continue
        return r
    return None


def enviar_telegram_lento(session: requests.Session, texto_html: str, cfg: ConfiguracionCarrilLento, ruta_excel: str) -> bool:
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
        r = _post_tg_con_429(
            session, f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage",
            json=payload, timeout=10,
        )
        if r is None or r.status_code != 200:
            return False
        if ruta_excel and os.path.isfile(ruta_excel):
            data_doc = {"chat_id": cfg.telegram_chat_id}
            if "message_thread_id" in payload:
                data_doc["message_thread_id"] = payload["message_thread_id"]
            with open(ruta_excel, "rb") as f_xlsx:
                _post_tg_con_429(
                    session, f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendDocument",
                    data=data_doc, files={"document": (os.path.basename(ruta_excel), f_xlsx)}, timeout=20,
                )
        return True
    except Exception:
        return False


def main():
    cfg = ConfiguracionCarrilLento()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    forzar_envio = a_bool(os.getenv("FORZAR_ENVIO_TELEGRAM"), False)

    estado_previo = {}
    ruta_prev = buscar_archivo_mas_reciente(cfg.archivo_estado_lento)
    if ruta_prev:
        try:
            with open(ruta_prev, "r", encoding="utf-8") as f:
                d = json.load(f)
                if isinstance(d, dict):
                    estado_previo = d
        except Exception:
            estado_previo = {}

    candidatos = cargar_candidatos_acumulacion(cfg)
    tickers_consulta = [c["ticker"] for c in candidatos]
    for cupo in (estado_previo.get("cupos_acumulacion") or []):
        if isinstance(cupo, dict):
            tk = normalizar_ticker(cupo.get("ticker"))
            if tk:
                tickers_consulta.append(tk)

    session = requests.Session()
    session.headers.update({"User-Agent": f"TraderCarrilLento/{VERSION_BOT}"})
    mercado_4h = evaluar_estructura_4h_binance(session, tickers_consulta, cfg)

    stats = dict(estado_previo.get("estadisticas") or {})
    stats.setdefault("pnl_cerrado_usd", 0.0)
    stats.setdefault("cerradas", 0)
    historial_cierres = list(estado_previo.get("historial_cierres") or [])

    cupos_act, eventos = gestionar_cupos_carril_lento(
        estado_previo.get("cupos_acumulacion") or [],
        candidatos, mercado_4h, historial_cierres, stats, ts_art, cfg,
    )

    estado_nuevo = {
        "bot": "TRADER IA CARRIL LENTO (ACUMULACIÓN SWING)",
        "version": VERSION_BOT, "actualizado_art": ts_art,
        "capital_lento_usd": cfg.capital_lento_usd, "estadisticas": stats,
        "eventos_ciclo": eventos, "cupos_acumulacion": cupos_act,
        "historial_cierres": historial_cierres[:150],
    }

    escribir_json_atomico(cfg.archivo_estado_lento, estado_nuevo)
    ruta_xlsx = construir_excel_salida(estado_nuevo, cfg)
    rep_html = construir_reporte_lento_html(estado_nuevo, cfg)
    escribir_texto_atomico(cfg.archivo_reporte_lento, rep_html + "\n")

    debe_notificar = forzar_envio or (not cfg.notificar_solo_eventos) or bool(eventos)
    if debe_notificar:
        ok = enviar_telegram_lento(session, rep_html, cfg, ruta_xlsx)
        print(f"📨 Reporte Carril Lento enviado a Topic {cfg.telegram_topic_id}: {'OK' if ok else 'ERROR'}", flush=True)
    else:
        print(f"🐢 [{ts_art}] Carril Lento actualizado sin eventos nuevos (cero ruido en Telegram).", flush=True)


if __name__ == "__main__":
    main()
