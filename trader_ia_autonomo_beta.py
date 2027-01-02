#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA • V8.1.0-ARQUITECTURA-BLINDADA (JSON-FIRST + PUENTE v1.9)
Separación estricta:
  Telegram (ej: "600" o "/meta 600")  -> estado_metas.json (Fuente de verdad)
  ASISTENTE / JEFE (Audita y Firma)   -> orden_paquete_trader.json + cola_relevos.json
  TRADER IA (3 Slots en relevo)       -> traders_vivo.json + trader_state.json
  SUPERVISOR LOCAL (Control P1-P10)   -> supervisor_control.jsonl
  PUENTE EN DOBLE VÍA CON v1.9:
    LEE     -> supervisor_general_orden.json (veto global de nuevas entradas)
    ESCRIBE -> supervisor_beta_status.json (telemetría exclusiva de Beta)
  ESPEJO UNIDIRECCIONAL (JSON->XLSX)  -> RESPALDO_TRADER_IA-v8.xlsx (sin pisar fórmulas)
"""

import argparse
import hashlib
import html
import json
import math
import os
import re
import subprocess
import sys
import time
import uuid
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone

for mod, pkg in [("requests", "requests"), ("openpyxl", "openpyxl")]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

TZ_ART = timezone(timedelta(hours=-3))
VERSION_BOT = "V8.1.0-BLINDADA"
DEFAULT_TELEGRAM_CHAT_ID = "-1003937091631"
DEFAULT_TELEGRAM_TOPIC_ID = 201126  # Respaldo trader ia beta

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX_OLD",
}

BINANCE_BASE_URLS = [
    "https://data-api.binance.vision",
    "https://api-gcp.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api.binance.com",
]

SLOTS_FIJOS = ["TRADER_1", "TRADER_2", "TRADER_3"]
DIAS_SEMANA_FILA = {0: 34, 1: 35, 2: 36, 3: 37, 4: 38, 5: 39, 6: 40}  # Lun..Dom -> C34:C40


# ============================================================
# UTILIDADES BASE
# ============================================================
def crear_sesion_resiliente(user_agent: str) -> requests.Session:
    s = requests.Session()
    retry = Retry(
        total=2,
        backoff_factor=0.3,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET", "POST"),
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=16, pool_maxsize=16)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({"User-Agent": user_agent})
    return s


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def a_float(val, default=None):
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else default
    s = str(val).replace("%", "").replace("+", "").replace("$", "").strip()
    if not s or s.upper() in {"N/A", "NAN", "NONE", "-", "—"}:
        return default
    m = re.search(r"-?\d[\d.,]*", s)
    if not m:
        return default
    num_s = m.group(0)
    if "," in num_s and "." in num_s:
        if num_s.rfind(".") > num_s.rfind(","):
            num_s = num_s.replace(",", "")
        else:
            num_s = num_s.replace(".", "").replace(",", ".")
    elif "," in num_s:
        partes = num_s.split(",")
        if len(partes) == 2 and len(partes[1]) == 3 and len(partes[0]) <= 3 and partes[0] != "0":
            num_s = "".join(partes)
        elif len(partes) > 2:
            num_s = "".join(partes)
        else:
            num_s = num_s.replace(",", ".")
    elif num_s.count(".") > 1:
        num_s = num_s.replace(".", "")
    try:
        f = float(num_s)
        return f if math.isfinite(f) else default
    except Exception:
        return default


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


def normalizar_ticker(raw) -> str:
    if not raw:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    if not s or s in EXCL_BASE or s.isdigit() or not re.match(r"^[A-Z0-9]+$", s):
        return ""
    return s


def _parsear_topic_id(raw: str, default: int = DEFAULT_TELEGRAM_TOPIC_ID) -> int:
    s = str(raw or "").strip()
    m = re.search(r"(\d+)$", s)
    if not m:
        return default
    val = int(m.group(1))
    return val if val > 0 else default


def escribir_celda_segura(ws, fila: int, col: int, valor) -> bool:
    celda = ws.cell(row=fila, column=col)
    if isinstance(celda, MergedCell):
        return False
    celda.value = valor
    return True


def escribir_json_atomico(ruta: str, payload: dict) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta:
        os.makedirs(carpeta, exist_ok=True)
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ruta)


def append_jsonl(ruta: str, registro: dict) -> None:
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta:
        os.makedirs(carpeta, exist_ok=True)
    with open(ruta, "a", encoding="utf-8") as f:
        f.write(json.dumps(registro, ensure_ascii=False) + "\n")


def leer_ultimas_lineas_jsonl(ruta: str, n: int = 15) -> list:
    if not ruta or not os.path.isfile(ruta):
        return []
    salida = []
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    salida.append(json.loads(line))
                except Exception:
                    continue
    except Exception:
        return []
    return salida[-n:]


def cargar_json(ruta: str, default: dict) -> dict:
    if not ruta or not os.path.isfile(ruta):
        return dict(default)
    try:
        with open(ruta, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else dict(default)
    except Exception:
        return dict(default)


def contar_nulls_json(obj) -> int:
    if obj is None:
        return 1
    if isinstance(obj, dict):
        return sum(contar_nulls_json(v) for v in obj.values())
    if isinstance(obj, list):
        return sum(contar_nulls_json(v) for v in obj)
    return 0


# ============================================================
# CONFIGURACIÓN ÚNICA BETA V8.1
# ============================================================
@dataclass
class ConfigBeta:
    archivo_excel_respaldo: str = field(
        default_factory=lambda: (os.getenv("ARCHIVO_EXCEL_RESPALDO") or "RESPALDO_TRADER_IA-v8.xlsx").strip()
    )
    # 4 JSON en vivo (fuente de verdad) + contrato existente
    archivo_estado_metas: str = field(
        default_factory=lambda: (os.getenv("ESTADO_METAS_JSON") or "estado_metas.json").strip()
    )
    archivo_cola_relevos: str = field(
        default_factory=lambda: (os.getenv("COLA_RELEVOS_JSON") or "cola_relevos.json").strip()
    )
    archivo_traders_vivo: str = field(
        default_factory=lambda: (os.getenv("TRADERS_VIVO_JSON") or "traders_vivo.json").strip()
    )
    archivo_supervisor_jsonl: str = field(
        default_factory=lambda: (os.getenv("SUPERVISOR_JSONL") or "supervisor_control.jsonl").strip()
    )
    archivo_orden_jefe: str = field(
        default_factory=lambda: (os.getenv("PASE_JEFE_JSON") or "orden_paquete_trader.json").strip()
    )
    archivo_state_trader: str = field(
        default_factory=lambda: (os.getenv("TRADER_STATE_JSON") or "trader_state.json").strip()
    )
    archivo_log_jsonl: str = field(
        default_factory=lambda: (os.getenv("TRADER_LOG_JSONL") or "trader_decisions_log.jsonl").strip()
    )
    # Puente en doble vía con Supervisor Gatekeeper v1.9
    archivo_supervisor_beta_status: str = field(
        default_factory=lambda: (os.getenv("SUPERVISOR_BETA_STATUS_JSON") or "supervisor_beta_status.json").strip()
    )
    archivo_supervisor_general_orden: str = field(
        default_factory=lambda: (os.getenv("SUPERVISOR_GENERAL_ORDEN_JSON") or "supervisor_general_orden.json").strip()
    )
    archivo_killswitch: str = field(
        default_factory=lambda: (os.getenv("KILLSWITCH_FILE") or ".stop").strip()
    )

    # Modo operativo y seguridad
    modo_operacion: str = field(default_factory=lambda: (os.getenv("MODO_OPERACION") or "SHADOW").strip().upper())
    trader_pausado: bool = field(default_factory=lambda: a_bool(os.getenv("TRADER_PAUSADO"), False))
    max_posiciones_abiertas: int = field(default_factory=lambda: int(float(os.getenv("MAX_POSICIONES_ABIERTAS") or 3)))
    capital_total_usd: float = field(default_factory=lambda: float(os.getenv("CAPITAL_TOTAL_USD") or 2000.0))
    reserva_usdt_pct: float = field(default_factory=lambda: float(os.getenv("RESERVA_USDT_PCT") or 15.0))
    meta_semanal_default_usd: float = field(default_factory=lambda: float(os.getenv("META_SEMANAL_USD") or 400.0))
    dias_operativos_semana: int = field(default_factory=lambda: int(float(os.getenv("DIAS_OPERATIVOS_SEMANA") or 7)))
    accion_al_cumplir_meta: str = field(default_factory=lambda: (os.getenv("ACCION_AL_CUMPLIR_META") or "PAUSAR_ENTRADAS").strip().upper())

    # Candados de Jefe
    max_spread_pct: float = field(default_factory=lambda: float(os.getenv("MAX_SPREAD_PCT") or 0.15))
    min_taker_60s_pct: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_60S_PCT") or 58.0))
    min_bid_ask_ratio: float = field(default_factory=lambda: float(os.getenv("MIN_BID_ASK_RATIO") or 1.20))
    min_vol_60s_usdt: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_60S_USDT") or 250.0))
    min_vol_surge_5m: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_SURGE_5M") or 1.50))
    min_taker_buy_5m_pct: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_BUY_5M_PCT") or 55.0))
    min_rr_tp1: float = field(default_factory=lambda: float(os.getenv("MIN_RR_TP1") or 2.0))
    stop_min_estructural_pct: float = field(default_factory=lambda: float(os.getenv("STOP_MIN_ESTRUCTURAL_PCT") or 2.50))
    escudo_btc_caida_5m_pct: float = field(default_factory=lambda: float(os.getenv("ESCUDO_BTC_CAIDA_5M_PCT") or -0.80))
    escudo_btc_caida_24h_pct: float = field(default_factory=lambda: float(os.getenv("ESCUDO_BTC_CAIDA_24H_PCT") or -4.50))
    cooldown_sl_min: float = field(default_factory=lambda: float(os.getenv("COOLDOWN_SL_MIN") or 240.0))
    max_cortes_veto: int = field(default_factory=lambda: int(float(os.getenv("MAX_CORTES_VETO") or 2)))
    comision_ida_vuelta_pct: float = field(default_factory=lambda: float(os.getenv("COMISION_IDA_VUELTA_PCT") or 0.20))
    intervalo_loop_seg: float = field(default_factory=lambda: max(10.0, float(os.getenv("INTERVALO_LOOP_SEG") or 30.0)))

    # Telegram exclusivo Beta (Topic 201126)
    telegram_bot_token: str = field(default_factory=lambda: (os.getenv("TELEGRAM_BOT_TOKEN") or "").strip())
    telegram_chat_id: str = field(default_factory=lambda: (os.getenv("TELEGRAM_CHAT_ID") or DEFAULT_TELEGRAM_CHAT_ID).strip())
    telegram_topic_id: int = field(
        default_factory=lambda: _parsear_topic_id(
            os.getenv("TELEGRAM_TOPIC_ID") or os.getenv("TELEGRAM_THREAD_ID") or "",
            DEFAULT_TELEGRAM_TOPIC_ID,
        )
    )
    telegram_allowed_user_id: str = field(default_factory=lambda: (os.getenv("TELEGRAM_ALLOWED_USER_ID") or "").strip())
    enviar_telegram_cada_ciclo: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_TELEGRAM_CADA_CICLO"), False))
    enviar_excel_telegram: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_EXCEL_TELEGRAM"), True))

    @property
    def capital_operable_usd(self) -> float:
        return round(self.capital_total_usd * (1.0 - self.reserva_usdt_pct / 100.0), 2)

    @property
    def asignacion_por_slot_usd(self) -> float:
        return round(self.capital_operable_usd / max(1, self.max_posiciones_abiertas), 2)


# ============================================================
# PUENTE EN DOBLE VÍA CON SUPERVISOR GATEKEEPER v1.9
# ============================================================
def leer_orden_supervisor_general(cfg: ConfigBeta) -> dict:
    """
    Lee supervisor_general_orden.json (propiedad exclusiva del Supervisor Gatekeeper).
    Si no existe todavía, permite operar con marca SIN_ORDEN_PREVIA.
    Si existe y trae permitir_nuevas_entradas=False, veta SOLO nuevas entradas
    (las posiciones abiertas se siguen gestionando normalmente).
    """
    ruta = cfg.archivo_supervisor_general_orden
    if not ruta or not os.path.isfile(ruta):
        return {
            "existe": False,
            "permitir_nuevas_entradas": True,
            "estado": "SIN_ORDEN_PREVIA",
            "motivo": "",
            "updated_at": "",
            "overall_status": "",
        }
    try:
        with open(ruta, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return {
                "existe": True,
                "permitir_nuevas_entradas": False,
                "estado": "ORDEN_INVALIDA",
                "motivo": "JSON_NO_ES_OBJETO",
                "updated_at": "",
                "overall_status": "FAIL",
            }
        permitir = data.get("permitir_nuevas_entradas")
        if permitir is None:
            permitir = True
        else:
            permitir = a_bool(permitir, False)
        return {
            "existe": True,
            "permitir_nuevas_entradas": permitir,
            "estado": "AUTORIZADO" if permitir else "VETO_GLOBAL",
            "motivo": str(data.get("motivo") or data.get("motivo_veto") or ""),
            "updated_at": str(data.get("updated_at_art") or data.get("timestamp_art") or data.get("generated_at") or ""),
            "overall_status": str(data.get("overall_status") or ""),
        }
    except Exception as exc:
        return {
            "existe": True,
            "permitir_nuevas_entradas": False,
            "estado": "ERROR_LECTURA_ORDEN",
            "motivo": f"ERR_{type(exc).__name__}",
            "updated_at": "",
            "overall_status": "FAIL",
        }


def escribir_supervisor_beta_status(
    cfg: ConfigBeta,
    estado_metas: dict,
    paquete: dict,
    res_trader: dict,
    orden_general: dict,
    excel_sync_ok: bool,
) -> dict:
    """
    Escribe supervisor_beta_status.json (propiedad exclusiva de Carril Rápido Beta)
    para que el Supervisor Gatekeeper v1.9 audite el estado vivo sin pisar archivos.
    """
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    state = res_trader.get("state") or {}
    pos = state.get("posiciones_abiertas") or {}
    stats = state.get("stats") or {}
    meta_sem = float(estado_metas.get("Meta_Semanal_USD", cfg.meta_semanal_default_usd))
    pnl_sem = round(sum(float(v or 0.0) for v in (estado_metas.get("pnl_diario_usd") or {}).values()), 2)

    payload = {
        "version": VERSION_BOT,
        "timestamp_art": ts_art,
        "id_ciclo": str(paquete.get("id_ciclo") or estado_metas.get("id_ciclo") or ""),
        "modo_operacion": cfg.modo_operacion,
        "kill_switch_activo": _kill_switch_activo(cfg),
        "autorizado_global_jefe": bool(paquete.get("autorizado_global")),
        "motivo_bloqueo_jefe": str(paquete.get("motivo_bloqueo") or ""),
        "orden_general_leida": orden_general,
        "meta_semanal_usd": round(meta_sem, 2),
        "pnl_semanal_usd": pnl_sem,
        "last_update_id": int(estado_metas.get("last_update_id", 0) or 0),
        "posiciones_abiertas_count": len(pos),
        "posiciones_abiertas": sorted(list(pos.keys())),
        "stats": stats,
        "accion": str(res_trader.get("accion") or "SIN_OPERACIONES"),
        "excel_archivo": os.path.basename(cfg.archivo_excel_respaldo),
        "excel_sync_ok": bool(excel_sync_ok),
        "escritura_atomica": "SI",
    }
    escribir_json_atomico(cfg.archivo_supervisor_beta_status, payload)
    return payload


# ============================================================
# GESTIÓN DE ESTADO_METAS.JSON + CAMBIO DE META POR TELEGRAM
# ============================================================
def _estado_metas_default(cfg: ConfigBeta) -> dict:
    return {
        "id_ciclo": "",
        "updated_at_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
        "Meta_Semanal_USD": round(cfg.meta_semanal_default_usd, 2),
        "Capital_Total_USD": round(cfg.capital_total_usd, 2),
        "Reserva_USDT_Pct": round(cfg.reserva_usdt_pct / 100.0, 4),
        "Slots_Activos": int(cfg.max_posiciones_abiertas),
        "Dias_Operativos_Semana": int(cfg.dias_operativos_semana),
        "Accion_Al_Cumplir_Meta": cfg.accion_al_cumplir_meta,
        "pnl_diario_usd": {"0": 0.0, "1": 0.0, "2": 0.0, "3": 0.0, "4": 0.0, "5": 0.0, "6": 0.0},
        "last_update_id": 0,
        "origen_cambio": "INIT",
        "escritura_atomica": "SI",
    }


def cargar_estado_metas(cfg: ConfigBeta) -> dict:
    default = _estado_metas_default(cfg)
    estado = cargar_json(cfg.archivo_estado_metas, default)
    for k, v in default.items():
        if k not in estado:
            estado[k] = v
    if not isinstance(estado.get("pnl_diario_usd"), dict):
        estado["pnl_diario_usd"] = default["pnl_diario_usd"]
    cfg.capital_total_usd = float(estado.get("Capital_Total_USD", cfg.capital_total_usd))
    cfg.reserva_usdt_pct = float(estado.get("Reserva_USDT_Pct", cfg.reserva_usdt_pct / 100.0)) * 100.0
    cfg.max_posiciones_abiertas = int(estado.get("Slots_Activos", cfg.max_posiciones_abiertas))
    cfg.dias_operativos_semana = int(estado.get("Dias_Operativos_Semana", cfg.dias_operativos_semana))
    cfg.accion_al_cumplir_meta = str(estado.get("Accion_Al_Cumplir_Meta", cfg.accion_al_cumplir_meta)).upper()
    return estado


def revisar_comandos_telegram(session: requests.Session, cfg: ConfigBeta, estado_metas: dict) -> tuple:
    """
    Lee mensajes nuevos del topic configurado:
    - "600" o "/meta 600" -> actualiza Meta_Semanal_USD automáticamente
    - "/dias 5" o "/dias 7" -> actualiza Dias_Operativos_Semana
    - "/accion PAUSAR_ENTRADAS" o "/accion SOLO_AVISAR"
    """
    if not cfg.telegram_bot_token or not cfg.telegram_chat_id:
        return estado_metas, ""

    last_id = int(estado_metas.get("last_update_id", 0) or 0)
    url = f"https://api.telegram.org/bot{cfg.telegram_bot_token}/getUpdates"
    try:
        r = session.get(url, params={"offset": last_id + 1, "timeout": 1}, timeout=6)
        if r.status_code != 200:
            return estado_metas, ""
        resp = r.json()
    except Exception:
        return estado_metas, ""

    if not resp.get("ok"):
        return estado_metas, ""

    max_uid = last_id
    cambios = []
    allowed_uid = int(cfg.telegram_allowed_user_id) if cfg.telegram_allowed_user_id.isdigit() else None
    ahora_str = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")

    for upd in resp.get("result", []):
        max_uid = max(max_uid, int(upd.get("update_id", 0)))
        msg = upd.get("message") or upd.get("edited_message") or {}
        chat_id = str((msg.get("chat") or {}).get("id") or "")
        thread_id = msg.get("message_thread_id")
        user_id = (msg.get("from") or {}).get("id")
        texto = (msg.get("text") or "").strip()

        if chat_id != str(cfg.telegram_chat_id):
            continue
        if cfg.telegram_topic_id and thread_id != cfg.telegram_topic_id:
            continue
        if allowed_uid is not None and user_id != allowed_uid:
            continue

        # 1) "600" / "600.50" / "600,50" / "/meta 600"
        m_meta = re.fullmatch(r"(?:/meta\s+)?(\d+(?:[.,]\d{1,2})?)", texto, flags=re.IGNORECASE)
        if m_meta:
            val = float(m_meta.group(1).replace(",", "."))
            if val > 0:
                ant = float(estado_metas.get("Meta_Semanal_USD", 0.0))
                estado_metas["Meta_Semanal_USD"] = round(val, 2)
                estado_metas["updated_at_art"] = ahora_str
                estado_metas["origen_cambio"] = "TELEGRAM"
                cambios.append(f"Meta semanal: ${ant:,.2f} -> ${val:,.2f}")
                append_jsonl(cfg.archivo_supervisor_jsonl, {
                    "fecha_hora_art": ahora_str,
                    "id_ciclo": estado_metas.get("id_ciclo") or "",
                    "modulo": "ESTADO_METAS",
                    "pregunta_id": "P10",
                    "evidencia": f"Meta semanal cambiada por Telegram: ${ant:,.2f} -> ${val:,.2f}",
                    "dictamen": "OK",
                    "alerta_enviada": "SI",
                    "accion": "SYNC_EXCEL",
                })
                continue

        # 2) "/dias 5" o "/dias 7"
        m_dias = re.fullmatch(r"/dias\s+(5|7)", texto, flags=re.IGNORECASE)
        if m_dias:
            d = int(m_dias.group(1))
            estado_metas["Dias_Operativos_Semana"] = d
            estado_metas["updated_at_art"] = ahora_str
            estado_metas["origen_cambio"] = "TELEGRAM"
            cfg.dias_operativos_semana = d
            cambios.append(f"Días operativos: {d}d")
            continue

        # 3) "/accion PAUSAR_ENTRADAS" o "/accion SOLO_AVISAR"
        m_acc = re.fullmatch(r"/accion\s+(PAUSAR_ENTRADAS|SOLO_AVISAR)", texto, flags=re.IGNORECASE)
        if m_acc:
            ac = m_acc.group(1).upper()
            estado_metas["Accion_Al_Cumplir_Meta"] = ac
            estado_metas["updated_at_art"] = ahora_str
            estado_metas["origen_cambio"] = "TELEGRAM"
            cfg.accion_al_cumplir_meta = ac
            cambios.append(f"Acción meta: {ac}")
            continue

    if max_uid > last_id:
        estado_metas["last_update_id"] = max_uid

    if cambios or max_uid > last_id:
        estado_metas["escritura_atomica"] = "SI"
        escribir_json_atomico(cfg.archivo_estado_metas, estado_metas)

    if cambios:
        meta = float(estado_metas["Meta_Semanal_USD"])
        d_op = max(1, int(estado_metas.get("Dias_Operativos_Semana", 7)))
        pnl_sem = sum(float(v or 0.0) for v in (estado_metas.get("pnl_diario_usd") or {}).values())
        falta = max(0.0, meta - pnl_sem)
        msg_ok = (
            f"✅ <b>CONFIG ACTUALIZADA POR TELEGRAM</b>\n"
            + "\n".join(f"• {html.escape(c)}" for c in cambios)
            + f"\n📅 Diario ({d_op}d): <b>${meta / d_op:,.2f}</b> | 7d: ${meta / 7:,.2f} | 5d: ${meta / 5:,.2f}"
            + f"\n💰 Acumulado sem: <b>${pnl_sem:+.2f}</b> | Falta: <b>${falta:,.2f}</b>"
            + f"\n🔄 Guardado en <code>{html.escape(cfg.archivo_estado_metas)}</code>"
        )
        try:
            session.post(
                f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage",
                json={
                    "chat_id": cfg.telegram_chat_id,
                    "message_thread_id": cfg.telegram_topic_id,
                    "text": msg_ok,
                    "parse_mode": "HTML",
                },
                timeout=10,
            )
        except Exception as exc:
            print(f"[TG] Error confirmando /meta: {exc}", flush=True)

    return estado_metas, " | ".join(cambios)


# ============================================================
# CLIENTE BINANCE (Batch + vela cerrada + microestructura)
# ============================================================
def _get_json(session: requests.Session, url: str, params: dict = None, timeout: float = 4.0):
    for intento, espera in enumerate((0.15, 0.45)):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
        except Exception:
            pass
        if intento == 0:
            time.sleep(espera)
    return None


def _ema_serie(valores: list, periodo: int) -> list:
    if not valores:
        return []
    k = 2.0 / (periodo + 1.0)
    out = [valores[0]]
    for v in valores[1:]:
        out.append(v * k + out[-1] * (1.0 - k))
    return out


def obtener_precios_batch(session: requests.Session, tickers: list) -> tuple:
    objetivos = sorted({t for t in (normalizar_ticker(x) for x in tickers) if t} | {"BTC"})
    symbols_param = json.dumps([f"{tk}USDT" for tk in objetivos], separators=(",", ":"))
    for base in BINANCE_BASE_URLS:
        data = _get_json(session, f"{base}/api/v3/ticker/24hr", params={"symbols": symbols_param}, timeout=6.0)
        if isinstance(data, list) and data:
            mapa = {}
            for item in data:
                tk = normalizar_ticker(item.get("symbol"))
                px = a_float(item.get("lastPrice"), None)
                c24 = a_float(item.get("priceChangePercent"), None)
                if tk and px is not None and px > 0:
                    mapa[tk] = {"precio": px, "var_24h": round(c24, 2) if c24 is not None else None}
            return mapa, base
    return {}, BINANCE_BASE_URLS[0]


def evaluar_btc_vivo(session: requests.Session, base: str, mapa: dict, cfg: ConfigBeta) -> dict:
    if "BTC" not in mapa or mapa["BTC"]["var_24h"] is None:
        return {"btc_live_ok": False, "btc_var_5m": None, "btc_var_24h": None, "btc_shock": True, "motivo": "SIN_BTC_TICKER"}
    kl = _get_json(session, f"{base}/api/v3/klines", params={"symbol": "BTCUSDT", "interval": "5m", "limit": 4}, timeout=4.0)
    if not isinstance(kl, list) or len(kl) < 3:
        return {"btc_live_ok": False, "btc_var_5m": None, "btc_var_24h": mapa["BTC"]["var_24h"], "btc_shock": True, "motivo": "SIN_BTC_KLINES_5M"}
    c_cerrada = a_float(kl[-2][4], None)
    c_prev = a_float(kl[-3][4], None)
    if not c_cerrada or not c_prev or c_prev <= 0:
        return {"btc_live_ok": False, "btc_var_5m": None, "btc_var_24h": mapa["BTC"]["var_24h"], "btc_shock": True, "motivo": "BTC_VELA_INVALIDA"}
    btc_5m = round(((c_cerrada - c_prev) / c_prev) * 100.0, 2)
    btc_24h = mapa["BTC"]["var_24h"]
    shock = (btc_5m <= cfg.escudo_btc_caida_5m_pct) or (btc_24h <= cfg.escudo_btc_caida_24h_pct)
    return {"btc_live_ok": True, "btc_var_5m": btc_5m, "btc_var_24h": btc_24h, "btc_shock": shock, "motivo": "BTC_SHOCK" if shock else "OK"}


def evaluar_vela_5m_cerrada(session: requests.Session, base: str, symbol: str, cfg: ConfigBeta) -> dict:
    kl = _get_json(session, f"{base}/api/v3/klines", params={"symbol": symbol, "interval": "5m", "limit": 40}, timeout=4.5)
    if not isinstance(kl, list) or len(kl) < 28:
        return {"dato_5m_ok": False, "motivo": "SIN_5M_VALIDO"}
    cerradas = kl[:-1]
    opens = [a_float(k[1], 0.0) for k in cerradas]
    highs = [a_float(k[2], 0.0) for k in cerradas]
    lows = [a_float(k[3], 0.0) for k in cerradas]
    closes = [a_float(k[4], 0.0) for k in cerradas]
    vols = [a_float(k[5], 0.0) for k in cerradas]
    takers = [a_float(k[9], 0.0) for k in cerradas]
    if vols[-1] <= 0 or closes[-1] <= 0:
        return {"dato_5m_ok": False, "motivo": "VELA_5M_VACIA"}

    ema7 = _ema_serie(closes, 7)[-1]
    ema25 = _ema_serie(closes, 25)[-1]
    vol_base = sum(vols[-21:-1]) / 20.0 if len(vols) >= 21 else (sum(vols[:-1]) / max(1, len(vols) - 1))
    vol_mult = round(vols[-1] / vol_base, 2) if vol_base > 0 else 0.0
    taker_pct = round((takers[-1] / vols[-1]) * 100.0, 1)
    rango = max(1e-12, highs[-1] - lows[-1])
    mecha_sup = round((highs[-1] - max(opens[-1], closes[-1])) / rango, 2)

    alcista = closes[-1] > opens[-1] and closes[-1] > ema7 and ema7 >= ema25 * 0.998
    flujo_ok = vol_mult >= cfg.min_vol_surge_5m and taker_pct >= cfg.min_taker_buy_5m_pct
    sin_rechazo = mecha_sup < 0.45
    ok = alcista and flujo_ok and sin_rechazo
    motivo = "OK" if ok else (
        "RECHAZO_MECHA" if not sin_rechazo else ("FLUJO_5M_DEBIL" if not flujo_ok else "SIN_QUIEBRE_EMA7")
    )
    return {
        "dato_5m_ok": True,
        "vela_cerrada_ok": ok,
        "vol_5m_mult": vol_mult,
        "taker_buy_pct": taker_pct,
        "mecha_sup_ratio": mecha_sup,
        "cierre_5m": closes[-1],
        "motivo": motivo,
    }


def evaluar_microestructura_vivo(session: requests.Session, base: str, symbol: str, cfg: ConfigBeta) -> dict:
    depth = _get_json(session, f"{base}/api/v3/depth", params={"symbol": symbol, "limit": 20}, timeout=2.5)
    if not isinstance(depth, dict) or not depth.get("bids") or not depth.get("asks"):
        return {"micro_ok": False, "motivo": "SIN_DEPTH"}
    bids = [(a_float(p, 0.0), a_float(q, 0.0)) for p, q in depth["bids"][:20]]
    asks = [(a_float(p, 0.0), a_float(q, 0.0)) for p, q in depth["asks"][:20]]
    best_bid, best_ask = bids[0][0], asks[0][0]
    if best_bid <= 0 or best_ask <= 0:
        return {"micro_ok": False, "motivo": "DEPTH_INVALIDO"}
    spread_pct = round(((best_ask - best_bid) / best_bid) * 100.0, 4)
    bid_ask_ratio = round(sum(p * q for p, q in bids) / max(1e-9, sum(p * q for p, q in asks)), 2)

    trades = _get_json(session, f"{base}/api/v3/aggTrades", params={"symbol": symbol, "limit": 500}, timeout=2.5)
    if not isinstance(trades, list) or not trades:
        return {"micro_ok": False, "motivo": "SIN_AGG_TRADES"}
    ahora_ms = time.time() * 1000.0
    total_usdt = buy_usdt = 0.0
    for tr in trades:
        if ahora_ms - (a_float(tr.get("T"), 0.0) or 0.0) > 60_000.0:
            continue
        monto = (a_float(tr.get("p"), 0.0) or 0.0) * (a_float(tr.get("q"), 0.0) or 0.0)
        total_usdt += monto
        if not tr.get("m", True):
            buy_usdt += monto
    taker_60s = round((buy_usdt / total_usdt) * 100.0, 1) if total_usdt > 0 else 0.0

    if spread_pct > cfg.max_spread_pct:
        return {"micro_ok": False, "spread_pct": spread_pct, "motivo": f"SPREAD_ALTO_{spread_pct:.3f}%"}
    if total_usdt < cfg.min_vol_60s_usdt:
        return {"micro_ok": False, "vol_60s_usdt": round(total_usdt, 2), "motivo": "VOL_60S_BAJO"}
    if taker_60s < cfg.min_taker_60s_pct:
        return {"micro_ok": False, "taker_60s_pct": taker_60s, "motivo": f"TAKER_60S_BAJO_{taker_60s:.1f}%"}
    if bid_ask_ratio < cfg.min_bid_ask_ratio:
        return {"micro_ok": False, "bid_ask_ratio": bid_ask_ratio, "motivo": f"BID_ASK_BAJO_{bid_ask_ratio:.2f}"}

    return {
        "micro_ok": True,
        "spread_pct": spread_pct,
        "taker_60s_pct": taker_60s,
        "bid_ask_ratio": bid_ask_ratio,
        "vol_60s_usdt": round(total_usdt, 2),
        "motivo": "OK",
    }


# ============================================================
# ASISTENTE + JEFE -> orden_paquete_trader.json + cola_relevos.json
# ============================================================
def _leer_metadata_excel(ws) -> tuple:
    id_ciclo = ""
    actualizado = ""
    for c in range(1, ws.max_column + 1):
        val = str(ws.cell(2, c).value or "").strip()
        if val.lower().startswith("id_ciclo"):
            id_ciclo = str(ws.cell(2, c + 1).value or "").strip()
        elif val.lower().startswith("actualizado"):
            actualizado = str(ws.cell(2, c + 1).value or "").strip()
    return id_ciclo, actualizado


def _leer_tabla_hoja(wb, nombre_hoja: str) -> list:
    if nombre_hoja not in wb.sheetnames:
        return []
    ws = wb[nombre_hoja]
    headers = [str(ws.cell(4, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    if not any(headers):
        return []
    filas = []
    for r in range(5, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, len(headers) + 1)]
        if not any(v is not None and str(v).strip() != "" for v in vals):
            continue
        filas.append({headers[i]: vals[i] for i in range(len(headers)) if headers[i]})
    return filas


def ejecutar_jefe_auditor(session: requests.Session, cfg: ConfigBeta) -> dict:
    t0 = time.time()
    ruta = cfg.archivo_excel_respaldo
    ahora_str = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    if not os.path.isfile(ruta):
        paquete = {
            "version": VERSION_BOT,
            "id_ciclo": f"ERR-{ahora_art().strftime('%Y%m%d-%H%M%S')}",
            "actualizado_art": ahora_str,
            "autorizado_global": False,
            "motivo_bloqueo": f"NO_EXISTE_{os.path.basename(ruta)}",
            "ordenes": [],
        }
        escribir_json_atomico(cfg.archivo_orden_jefe, paquete)
        escribir_json_atomico(cfg.archivo_cola_relevos, {
            "id_ciclo": paquete["id_ciclo"],
            "timestamp_art": ahora_str,
            "escritura_atomica": "SI",
            "candidatos": [],
        })
        return paquete

    wb = load_workbook(ruta, data_only=True)
    try:
        ws_ref = wb["5_RELEVOS_URGENCIA"] if "5_RELEVOS_URGENCIA" in wb.sheetnames else wb[wb.sheetnames[0]]
        id_ciclo, actualizado_xl = _leer_metadata_excel(ws_ref)
        rojas_comp = _leer_tabla_hoja(wb, "2_COMPRIMIDAS_ROJA")
        relevos = _leer_tabla_hoja(wb, "5_RELEVOS_URGENCIA")
    finally:
        wb.close()

    if not id_ciclo:
        paquete = {
            "version": VERSION_BOT,
            "id_ciclo": "",
            "actualizado_art": ahora_str,
            "autorizado_global": False,
            "motivo_bloqueo": "EXCEL_SIN_ID_CICLO",
            "ordenes": [],
        }
        escribir_json_atomico(cfg.archivo_orden_jefe, paquete)
        return paquete

    rojas_set = {normalizar_ticker(r.get("Moneda")) for r in rojas_comp if normalizar_ticker(r.get("Moneda"))}
    candidatas = []
    for row in relevos:
        tk = normalizar_ticker(row.get("Moneda"))
        if not tk or tk == "BTC":
            continue
        candidatas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "rank": int(a_float(row.get("Rank") or row.get("Prioridad_Rank"), 99) or 99),
            "prioridad_pct": a_float(row.get("Prioridad_Pct"), None),
            "urgencia_pct": a_float(row.get("Urgencia_Pct"), None),
            "stop_excel": a_float(row.get("Stop_Loss_E4") or row.get("Stop_Loss"), None),
            "tp1_excel": a_float(row.get("TP1_E4") or row.get("TP1_15_5"), None),
            "en_rojas_comp": tk in rojas_set,
            "estado_jefe_xl": str(row.get("Estado_Jefe") or "").strip().upper(),
        })

    mapa, base_activa = obtener_precios_batch(session, [c["ticker"] for c in candidatas])
    if not mapa:
        paquete = {
            "version": VERSION_BOT,
            "id_ciclo": id_ciclo,
            "actualizado_art": ahora_str,
            "autorizado_global": False,
            "motivo_bloqueo": "SIN_BINANCE_LIVE",
            "ordenes": [],
        }
        escribir_json_atomico(cfg.archivo_orden_jefe, paquete)
        return paquete

    btc = evaluar_btc_vivo(session, base_activa, mapa, cfg)
    ordenes = []
    for c in candidatas[:12]:
        tk, sym = c["ticker"], c["symbol"]
        px = (mapa.get(tk) or {}).get("precio")
        vetos = []
        if not px or px <= 0:
            vetos.append("SIN_PRECIO_VIVO")
        if btc["btc_shock"]:
            vetos.append(btc["motivo"])
        if c["estado_jefe_xl"].startswith("VETO"):
            vetos.append(c["estado_jefe_xl"])

        sl_min = px * (1.0 - cfg.stop_min_estructural_pct / 100.0) if px else None
        sl = min(c["stop_excel"], sl_min) if (c["stop_excel"] and sl_min) else sl_min
        tp1 = c["tp1_excel"] if (c["tp1_excel"] and px and c["tp1_excel"] > px) else (px * 1.155 if px else None)
        rr = round((tp1 - px) / (px - sl), 2) if (px and sl and tp1 and px > sl) else 0.0
        if rr < cfg.min_rr_tp1:
            vetos.append(f"RR_BAJO_{rr:.2f}")

        info_5m = evaluar_vela_5m_cerrada(session, base_activa, sym, cfg) if not vetos else {}
        if not vetos and (not info_5m.get("dato_5m_ok") or not info_5m.get("vela_cerrada_ok")):
            vetos.append(info_5m.get("motivo", "SIN_5M_VALIDO"))

        micro = evaluar_microestructura_vivo(session, base_activa, sym, cfg) if not vetos else {}
        if not vetos and not micro.get("micro_ok"):
            vetos.append(micro.get("motivo", "MICRO_RECHAZADA"))

        autorizado = len(vetos) == 0
        ordenes.append({
            "ticker": tk,
            "symbol": sym,
            "rank": c["rank"],
            "prioridad_pct": c["prioridad_pct"],
            "urgencia_pct": c["urgencia_pct"],
            "precio_vivo": px,
            "stop_loss": round(sl, 8) if sl else None,
            "tp1": round(tp1, 8) if tp1 else None,
            "rr_tp1": rr,
            "autorizado": autorizado,
            "motivo_veto": "" if autorizado else " | ".join(vetos),
            "metricas_5m": info_5m,
            "micro": micro,
        })

    firma = hashlib.sha256(
        json.dumps([{"t": o["ticker"], "a": o["autorizado"], "c": id_ciclo} for o in ordenes], sort_keys=True).encode("utf-8")
    ).hexdigest()[:16]

    paquete = {
        "version": VERSION_BOT,
        "id_ciclo": id_ciclo,
        "excel_actualizado": actualizado_xl,
        "actualizado_art": ahora_str,
        "feed_hash": firma,
        "latencia_jefe_ms": int((time.time() - t0) * 1000),
        "btc": btc,
        "autorizado_global": btc["btc_live_ok"] and not btc["btc_shock"],
        "motivo_bloqueo": "" if (btc["btc_live_ok"] and not btc["btc_shock"]) else btc["motivo"],
        "ordenes": ordenes,
    }
    escribir_json_atomico(cfg.archivo_orden_jefe, paquete)

    cola = {
        "id_ciclo": id_ciclo,
        "timestamp_art": ahora_str,
        "escritura_atomica": "SI",
        "total_candidatos": len(ordenes),
        "autorizados": [o["ticker"] for o in ordenes if o.get("autorizado")],
        "candidatos": ordenes,
    }
    escribir_json_atomico(cfg.archivo_cola_relevos, cola)
    return paquete


# ============================================================
# TRADER IA (3 SLOTS FIJOS EN RELEVO CONTINUO) -> traders_vivo.json
# ============================================================
def _kill_switch_activo(cfg: ConfigBeta) -> bool:
    return cfg.trader_pausado or os.path.isfile(cfg.archivo_killswitch)


def _en_cooldown_o_veto(state: dict, tk: str, cfg: ConfigBeta, ahora_ts: float) -> tuple:
    info = (state.get("historial_monedas") or {}).get(tk) or {}
    if int(info.get("cortes_contra", 0)) >= cfg.max_cortes_veto:
        return True, "VETADA_POR_SL"
    ult_sl = float(info.get("ultimo_sl_epoch", 0.0))
    if ult_sl > 0 and (ahora_ts - ult_sl) < cfg.cooldown_sl_min * 60.0:
        return True, "COOLDOWN_SL"
    return False, ""


def _asignar_slot_libre(pos: dict) -> str:
    ocupados = {str(v.get("slot") or "") for v in pos.values()}
    for sl in SLOTS_FIJOS:
        if sl not in ocupados:
            return sl
    return "TRADER_1"


def ejecutar_trader_ia(paquete: dict, cfg: ConfigBeta, estado_metas: dict, orden_general: dict) -> dict:
    ahora_ts = time.time()
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    dia_idx = str(ahora_dt.weekday())  # 0=Lunes .. 6=Domingo

    state = cargar_json(cfg.archivo_state_trader, {
        "modo": cfg.modo_operacion,
        "posiciones_abiertas": {},
        "ejecuciones_id_ciclo": [],
        "historial_monedas": {},
        "cierres_recientes": [],
        "stats": {"ganadoras": 0, "perdedoras": 0, "empates_neutros": 0, "pnl_usd": 0.0},
    })

    if _kill_switch_activo(cfg):
        append_jsonl(cfg.archivo_log_jsonl, {
            "ts": ts_art, "id_ciclo": paquete.get("id_ciclo"), "modo": cfg.modo_operacion,
            "evento": "KILL_SWITCH_ACTIVO", "detalle": "Nuevas entradas congeladas",
        })
        return {"accion": "PAUSADO_KILLSWITCH", "state": state, "traders_vivo": cargar_json(cfg.archivo_traders_vivo, {})}

    meta_sem = float(estado_metas.get("Meta_Semanal_USD", cfg.meta_semanal_default_usd))
    pnl_sem_actual = sum(float(v or 0.0) for v in (estado_metas.get("pnl_diario_usd") or {}).values())
    meta_cumplida = meta_sem > 0 and pnl_sem_actual >= meta_sem
    pausar_por_meta = meta_cumplida and estado_metas.get("Accion_Al_Cumplir_Meta", "PAUSAR_ENTRADAS") == "PAUSAR_ENTRADAS"
    veto_supervisor = not bool(orden_general.get("permitir_nuevas_entradas", True))

    id_ciclo = str(paquete.get("id_ciclo") or "")
    pos = state.setdefault("posiciones_abiertas", {})
    for tk_old, p_old in pos.items():
        if not p_old.get("slot"):
            p_old["slot"] = _asignar_slot_libre({k: v for k, v in pos.items() if k != tk_old})

    precios_map = {o["ticker"]: o.get("precio_vivo") for o in paquete.get("ordenes", []) if o.get("precio_vivo")}
    acciones = []

    # 1. Gestión de posiciones abiertas (siempre activa aunque haya veto de nuevas entradas)
    for tk in list(pos.keys()):
        p_info = pos[tk]
        px = precios_map.get(tk)
        if not px or px <= 0:
            continue
        p_ent = float(p_info["precio_entrada"])
        sl = float(p_info["stop_loss"])
        tp1 = float(p_info["tp1"])
        asig = float(p_info["asignacion_usd"])
        rend_neto = (((px - p_ent) / p_ent) * 100.0) - cfg.comision_ida_vuelta_pct
        pnl_usd = round(asig * (rend_neto / 100.0), 2)
        p_info["precio_actual"] = px
        p_info["pnl_abierto_usd"] = pnl_usd

        cierre_tipo = ""
        if px <= sl:
            cierre_tipo = "STOP_LOSS_ESTRUCTURAL"
        elif px >= tp1:
            cierre_tipo = "TP1_ALCANZADO"

        if cierre_tipo:
            slot_usado = p_info.get("slot", "TRADER_1")
            del pos[tk]
            st = state.setdefault("stats", {"ganadoras": 0, "perdedoras": 0, "empates_neutros": 0, "pnl_usd": 0.0})
            st["pnl_usd"] = round(float(st.get("pnl_usd", 0.0)) + pnl_usd, 2)

            pnl_dias = estado_metas.setdefault("pnl_diario_usd", {})
            pnl_dias[dia_idx] = round(float(pnl_dias.get(dia_idx, 0.0)) + pnl_usd, 2)
            estado_metas["updated_at_art"] = ts_art

            if pnl_usd > 0:
                st["ganadoras"] = int(st.get("ganadoras", 0)) + 1
                resultado = "GANADORA"
                mejora = "Ejecución alineada; validar si trailing captura más recorrido."
            elif pnl_usd < 0:
                st["perdedoras"] = int(st.get("perdedoras", 0)) + 1
                resultado = "PERDEDORA"
                hm = state.setdefault("historial_monedas", {}).setdefault(tk, {"cortes_contra": 0})
                hm["cortes_contra"] = int(hm.get("cortes_contra", 0)) + 1
                hm["ultimo_sl_epoch"] = ahora_ts
                mejora = "Revisar entrada en 5m / volumen previo al stop para evitar falsos quiebres."
            else:
                st["empates_neutros"] = int(st.get("empates_neutros", 0)) + 1
                resultado = "EMPATE_NEUTRO"
                mejora = "Salida neutra; sin deterioro de capital."

            cierre_rec = {
                "slot": slot_usado,
                "moneda": tk,
                "par_spot": p_info.get("symbol", f"{tk}USDT"),
                "fecha_entrada": p_info.get("abierta_art", ""),
                "precio_entrada": p_ent,
                "fecha_salida": ts_art,
                "precio_salida": px,
                "capital_usd": asig,
                "pnl_neto_usd": pnl_usd,
                "motivo_salida": cierre_tipo,
                "detalle_operacion": f"{resultado} | Rnd neto {rend_neto:+.2f}%",
                "analisis_mejora": mejora,
            }
            state.setdefault("cierres_recientes", []).append(cierre_rec)
            state["cierres_recientes"] = state["cierres_recientes"][-50:]

            append_jsonl(cfg.archivo_log_jsonl, {
                "ts": ts_art, "id_ciclo": id_ciclo, "modo": cfg.modo_operacion,
                "ticker": tk, "slot": slot_usado, "evento": cierre_tipo, "resultado": resultado, "pnl_usd": pnl_usd,
            })
            append_jsonl(cfg.archivo_supervisor_jsonl, {
                "fecha_hora_art": ts_art,
                "id_ciclo": id_ciclo,
                "modulo": f"TRADER_VIVO ({slot_usado})",
                "pregunta_id": "P8 / P9",
                "evidencia": f"Cierre {tk}: {cierre_tipo} | PnL=${pnl_usd:+.2f}",
                "dictamen": "OK",
                "alerta_enviada": "NO",
                "accion": mejora,
            })
            acciones.append(f"CIERRE {slot_usado}/{tk} ({cierre_tipo}: ${pnl_usd:+.2f})")

    # 2. Nuevas entradas idempotentes (respetando veto Supervisor v1.9 + meta semanal)
    if veto_supervisor:
        mot_sup = orden_general.get("motivo") or orden_general.get("estado") or "VETO_GLOBAL"
        append_jsonl(cfg.archivo_log_jsonl, {
            "ts": ts_art, "id_ciclo": id_ciclo, "modo": cfg.modo_operacion,
            "evento": "VETO_SUPERVISOR_GENERAL", "detalle": mot_sup,
        })
        acciones.append(f"VETO_SUPERVISOR_V1.9 ({mot_sup})")
    elif pausar_por_meta:
        acciones.append(f"PAUSA_META_CUMPLIDA (${pnl_sem_actual:.2f}/${meta_sem:.2f})")
    elif paquete.get("autorizado_global") and id_ciclo:
        ej_keys = set(state.setdefault("ejecuciones_id_ciclo", []))
        for o in paquete.get("ordenes", []):
            tk = o["ticker"]
            if len(pos) >= cfg.max_posiciones_abiertas:
                break
            if not o.get("autorizado"):
                continue
            idem_key = f"{id_ciclo}|{tk}|TRAMO1"
            if idem_key in ej_keys or tk in pos:
                continue
            bloq, mot = _en_cooldown_o_veto(state, tk, cfg, ahora_ts)
            if bloq:
                continue

            slot_libre = _asignar_slot_libre(pos)
            asig = cfg.asignacion_por_slot_usd
            pos[tk] = {
                "slot": slot_libre,
                "id_ciclo": id_ciclo,
                "symbol": o["symbol"],
                "modo": cfg.modo_operacion,
                "precio_entrada": o["precio_vivo"],
                "precio_actual": o["precio_vivo"],
                "stop_loss": o["stop_loss"],
                "tp1": o["tp1"],
                "asignacion_usd": asig,
                "abierta_art": ts_art,
                "motivo_entrada": f"Autorizado Jefe | R:R {o.get('rr_tp1', 0):.2f}",
            }
            state["ejecuciones_id_ciclo"].append(idem_key)
            ej_keys.add(idem_key)
            append_jsonl(cfg.archivo_log_jsonl, {
                "ts": ts_art, "id_ciclo": id_ciclo, "modo": cfg.modo_operacion,
                "ticker": tk, "slot": slot_libre, "evento": "ENTRADA_SPOT", "precio": o["precio_vivo"],
                "stop_loss": o["stop_loss"], "tp1": o["tp1"], "rr_tp1": o["rr_tp1"],
            })
            acciones.append(f"ENTRADA [{cfg.modo_operacion}] {slot_libre}/{tk} @ {o['precio_vivo']}")

        state["ejecuciones_id_ciclo"] = state["ejecuciones_id_ciclo"][-500:]

    estado_metas["id_ciclo"] = id_ciclo
    estado_metas["updated_at_art"] = ts_art
    estado_metas["escritura_atomica"] = "SI"
    escribir_json_atomico(cfg.archivo_estado_metas, estado_metas)

    slots_payload = {}
    for sl in SLOTS_FIJOS:
        encontrado = next(((tk, info) for tk, info in pos.items() if info.get("slot") == sl), None)
        if encontrado:
            tk_a, inf = encontrado
            slots_payload[sl] = {
                "estado": "ACTIVO",
                "moneda_par": inf.get("symbol", f"{tk_a}USDT"),
                "capital_asignado": inf.get("asignacion_usd", cfg.asignacion_por_slot_usd),
                "fecha_entrada": inf.get("abierta_art", ""),
                "precio_entrada": inf.get("precio_entrada"),
                "precio_actual": inf.get("precio_actual", inf.get("precio_entrada")),
                "stop_loss": inf.get("stop_loss"),
                "tp1": inf.get("tp1"),
                "trailing": "OFF",
                "motivo_entrada": inf.get("motivo_entrada", "EN OPERACIÓN"),
            }
        else:
            motivo_libre = "VETO SUPERVISOR v1.9" if veto_supervisor else ("META SEMANAL CUMPLIDA" if pausar_por_meta else "Sin posición abierta • listo p/ relevo")
            slots_payload[sl] = {
                "estado": "PAUSADO" if (veto_supervisor or pausar_por_meta) else "EN ESPERA",
                "moneda_par": "",
                "capital_asignado": cfg.asignacion_por_slot_usd,
                "fecha_entrada": "",
                "precio_entrada": "",
                "precio_actual": "",
                "stop_loss": "",
                "tp1": "",
                "trailing": "OFF",
                "motivo_entrada": motivo_libre,
            }

    traders_vivo = {
        "id_ciclo": id_ciclo,
        "timestamp_art": ts_art,
        "escritura_atomica": "SI",
        "slots": slots_payload,
        "cierres_recientes": state.get("cierres_recientes", []),
        "stats": state.get("stats", {}),
    }
    escribir_json_atomico(cfg.archivo_traders_vivo, traders_vivo)
    escribir_json_atomico(cfg.archivo_state_trader, state)
    return {"accion": " | ".join(acciones) if acciones else "SIN_OPERACIONES", "state": state, "traders_vivo": traders_vivo}


# ============================================================
# ESPEJO UNIDIRECCIONAL: JSON -> XLSX (compatible con v7 y v8)
# ============================================================
def sincronizar_excel_desde_json(cfg: ConfigBeta, estado_metas: dict, paquete: dict, traders_vivo: dict) -> bool:
    ruta = cfg.archivo_excel_respaldo
    if not os.path.isfile(ruta):
        print(f"[SYNC] Omitido: no existe {ruta}", flush=True)
        return False

    try:
        wb = load_workbook(ruta, data_only=False)
    except Exception as exc:
        print(f"[SYNC] Error abriendo {ruta}: {exc}", flush=True)
        return False

    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    id_ciclo = str(paquete.get("id_ciclo") or estado_metas.get("id_ciclo") or "")

    # 1) 0_CALCULADORA_METAS (solo celdas de entrada, sin pisar fórmulas ni celdas combinadas)
    if "0_CALCULADORA_METAS" in wb.sheetnames:
        ws0 = wb["0_CALCULADORA_METAS"]
        escribir_celda_segura(ws0, 3, 2, float(estado_metas.get("Meta_Semanal_USD", cfg.meta_semanal_default_usd)))
        escribir_celda_segura(ws0, 7, 2, float(estado_metas.get("Capital_Total_USD", cfg.capital_total_usd)))
        escribir_celda_segura(ws0, 8, 2, float(estado_metas.get("Reserva_USDT_Pct", cfg.reserva_usdt_pct / 100.0)))
        escribir_celda_segura(ws0, 9, 2, int(estado_metas.get("Slots_Activos", cfg.max_posiciones_abiertas)))
        escribir_celda_segura(ws0, 10, 2, int(estado_metas.get("Dias_Operativos_Semana", cfg.dias_operativos_semana)))
        escribir_celda_segura(ws0, 21, 2, str(estado_metas.get("Accion_Al_Cumplir_Meta", cfg.accion_al_cumplir_meta)))
        if id_ciclo:
            escribir_celda_segura(ws0, 2, 6, id_ciclo)
        escribir_celda_segura(ws0, 2, 7, ts_art)

        pnl_dias = estado_metas.get("pnl_diario_usd") or {}
        for d_idx, fila in DIAS_SEMANA_FILA.items():
            escribir_celda_segura(ws0, fila, 3, round(float(pnl_dias.get(str(d_idx), 0.0)), 2))

    # 2) 8_TRADER_VIVO (3 slots + historial de cierres)
    if "8_TRADER_VIVO" in wb.sheetnames:
        ws8 = wb["8_TRADER_VIVO"]
        slots_data = (traders_vivo or {}).get("slots") or {}
        for i, sl in enumerate(SLOTS_FIJOS):
            r = 6 + i
            sd = slots_data.get(sl) or {}
            escribir_celda_segura(ws8, r, 2, sd.get("estado", "EN ESPERA"))
            escribir_celda_segura(ws8, r, 3, sd.get("moneda_par", ""))
            escribir_celda_segura(ws8, r, 5, sd.get("fecha_entrada", ""))
            escribir_celda_segura(ws8, r, 6, sd.get("precio_entrada", ""))
            escribir_celda_segura(ws8, r, 7, sd.get("precio_actual", ""))
            escribir_celda_segura(ws8, r, 8, sd.get("stop_loss", ""))
            escribir_celda_segura(ws8, r, 9, sd.get("tp1", ""))
            escribir_celda_segura(ws8, r, 10, sd.get("trailing", "OFF"))
            escribir_celda_segura(ws8, r, 13, sd.get("motivo_entrada", ""))

        cierres = (traders_vivo or {}).get("cierres_recientes") or []
        for idx, c in enumerate(cierres[-20:]):
            r = 25 + idx
            escribir_celda_segura(ws8, r, 2, c.get("slot", ""))
            escribir_celda_segura(ws8, r, 3, c.get("moneda", ""))
            escribir_celda_segura(ws8, r, 4, c.get("par_spot", ""))
            escribir_celda_segura(ws8, r, 5, c.get("fecha_entrada", ""))
            escribir_celda_segura(ws8, r, 6, c.get("precio_entrada", ""))
            escribir_celda_segura(ws8, r, 7, c.get("fecha_salida", ""))
            escribir_celda_segura(ws8, r, 8, c.get("precio_salida", ""))
            escribir_celda_segura(ws8, r, 9, c.get("capital_usd", ""))
            escribir_celda_segura(ws8, r, 14, c.get("motivo_salida", ""))
            escribir_celda_segura(ws8, r, 15, c.get("detalle_operacion", ""))
            escribir_celda_segura(ws8, r, 16, c.get("analisis_mejora", ""))

    # 3) 7_SUPERVISOR_CONTROL (compatible con v7 y v8, protegido contra MergedCell)
    if "7_SUPERVISOR_CONTROL" in wb.sheetnames:
        ws7 = wb["7_SUPERVISOR_CONTROL"]
        es_v8 = "JSON EN VIVO" in str(ws7["A15"].value or "").upper()
        if es_v8:
            cola_obj = cargar_json(cfg.archivo_cola_relevos, {})
            meta_json_rows = [
                (17, estado_metas),
                (18, cola_obj),
                (19, traders_vivo),
                (20, {"id_ciclo": id_ciclo, "timestamp_art": ts_art, "escritura_atomica": "SI"}),
            ]
            for r, obj in meta_json_rows:
                escribir_celda_segura(ws7, r, 3, str(obj.get("id_ciclo") or id_ciclo))
                escribir_celda_segura(ws7, r, 4, str(obj.get("timestamp_art") or obj.get("updated_at_art") or ts_art))
                escribir_celda_segura(ws7, r, 5, "SI")
                escribir_celda_segura(ws7, r, 6, contar_nulls_json(obj))
            fila_log_inicio = 37
        else:
            fila_log_inicio = 20

        ultimos_logs = leer_ultimas_lineas_jsonl(cfg.archivo_supervisor_jsonl, n=15)
        for idx, ev in enumerate(ultimos_logs):
            r = fila_log_inicio + idx
            escribir_celda_segura(ws7, r, 1, str(ev.get("fecha_hora_art") or ""))
            escribir_celda_segura(ws7, r, 2, str(ev.get("id_ciclo") or ""))
            escribir_celda_segura(ws7, r, 3, str(ev.get("modulo") or ""))
            escribir_celda_segura(ws7, r, 4, str(ev.get("pregunta_id") or ""))
            escribir_celda_segura(ws7, r, 5, str(ev.get("evidencia") or ""))
            escribir_celda_segura(ws7, r, 6, str(ev.get("dictamen") or "OK"))
            if es_v8:
                escribir_celda_segura(ws7, r, 7, str(ev.get("alerta_enviada") or "NO"))
                escribir_celda_segura(ws7, r, 8, str(ev.get("accion") or ""))
            else:
                escribir_celda_segura(ws7, r, 7, str(ev.get("accion") or ""))

    tmp_xlsx = f"{ruta}.tmp.xlsx"
    try:
        wb.save(tmp_xlsx)
        wb.close()
        os.replace(tmp_xlsx, ruta)
        return True
    except Exception as exc:
        print(f"[SYNC] Error guardando {ruta}: {exc}", flush=True)
        return False


# ============================================================
# TELEGRAM EXCLUSIVO TOPIC 201126
# ============================================================
def enviar_telegram(session: requests.Session, cfg: ConfigBeta, texto_html: str, ruta_excel: str = "") -> bool:
    if not cfg.telegram_bot_token or not cfg.telegram_chat_id:
        print("[TG] Omitido: falta TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID", flush=True)
        return False

    ok_msg = False
    payload = {
        "chat_id": cfg.telegram_chat_id,
        "message_thread_id": cfg.telegram_topic_id,
        "text": texto_html[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    try:
        r = session.post(f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage", json=payload, timeout=12)
        ok_msg = r.status_code == 200
        if not ok_msg:
            print(f"[TG] sendMessage status={r.status_code} resp={r.text[:250]}", flush=True)
    except Exception as exc:
        print(f"[TG] Error sendMessage: {exc}", flush=True)

    if cfg.enviar_excel_telegram and ruta_excel and os.path.isfile(ruta_excel):
        try:
            with open(ruta_excel, "rb") as fh:
                r_doc = session.post(
                    f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendDocument",
                    data={"chat_id": cfg.telegram_chat_id, "message_thread_id": str(cfg.telegram_topic_id)},
                    files={"document": (os.path.basename(ruta_excel), fh)},
                    timeout=25,
                )
            return ok_msg or (r_doc.status_code == 200)
        except Exception as exc:
            print(f"[TG] Error sendDocument: {exc}", flush=True)
    return ok_msg


def construir_mensaje_html(
    paquete: dict,
    res_trader: dict,
    estado_metas: dict,
    orden_general: dict,
    cfg: ConfigBeta,
    cambio_tg: str = "",
) -> str:
    btc = paquete.get("btc") or {}
    st = (res_trader.get("state") or {}).get("stats") or {}
    abiertas = list(((res_trader.get("state") or {}).get("posiciones_abiertas") or {}).keys())
    autorizadas = [o["ticker"] for o in (paquete.get("ordenes") or []) if o.get("autorizado")]
    meta_sem = float(estado_metas.get("Meta_Semanal_USD", 0.0))
    pnl_sem = sum(float(v or 0.0) for v in (estado_metas.get("pnl_diario_usd") or {}).values())
    pct_meta = (pnl_sem / meta_sem * 100.0) if meta_sem > 0 else 0.0

    sup_estado = orden_general.get("estado") or "SIN_ORDEN_PREVIA"
    sup_mot = f" ({orden_general.get('motivo')})" if orden_general.get("motivo") else ""

    lineas = [
        f"🤖 <b>TRADER IA BETA {html.escape(VERSION_BOT)}</b> [{html.escape(cfg.modo_operacion)}]",
        f"Ciclo Excel: <code>{html.escape(str(paquete.get('id_ciclo') or 'SIN_ID'))}</code>",
        f"Supervisor v1.9: <b>{html.escape(sup_estado)}</b>{html.escape(sup_mot)}",
        f"Meta sem: <b>${meta_sem:,.2f}</b> | PnL sem: <b>${pnl_sem:+.2f}</b> ({pct_meta:.1f}%)",
        f"BTC 5m cerrado: <b>{btc.get('btc_var_5m')}%</b> | Shock: <b>{btc.get('btc_shock')}</b>",
        f"Jefe global: <b>{'AUTORIZADO' if paquete.get('autorizado_global') else 'BLOQUEADO'}</b> {html.escape(str(paquete.get('motivo_bloqueo') or ''))}",
        f"Señales autorizadas ({len(autorizadas)}): <code>{html.escape(', '.join(autorizadas) or 'Ninguna')}</code>",
        f"Posiciones abiertas ({len(abiertas)}/{cfg.max_posiciones_abiertas}): <code>{html.escape(', '.join(abiertas) or 'Ninguna')}</code>",
        f"Stats: G={st.get('ganadoras', 0)} | P={st.get('perdedoras', 0)} | Emp={st.get('empates_neutros', 0)} | PnL=${st.get('pnl_usd', 0.0):+.2f}",
        f"Acción: {html.escape(str(res_trader.get('accion')))}",
    ]
    if cambio_tg:
        lineas.append(f"Telegram: {html.escape(cambio_tg)}")
    return "\n".join(lineas)


def main():
    parser = argparse.ArgumentParser(description=f"TRADER IA BETA ({VERSION_BOT})")
    parser.add_argument("--once", action="store_true", help="Ejecutar un único ciclo y salir")
    parser.add_argument("--max-ciclos", type=int, default=None)
    parser.add_argument("--topic-id", "--thread-id", dest="topic_id", type=int, default=None)
    parser.add_argument("--chat-id", type=str, default=None)
    parser.add_argument("--modo", type=str, choices=["SHADOW", "LIVE"], default=None)
    parser.add_argument("--no-telegram", action="store_true")
    args = parser.parse_args()

    cfg = ConfigBeta()
    if args.topic_id is not None:
        cfg.telegram_topic_id = args.topic_id
    if args.chat_id:
        cfg.telegram_chat_id = args.chat_id.strip()
    if args.modo:
        cfg.modo_operacion = args.modo

    es_ci = os.getenv("GITHUB_ACTIONS", "").lower() == "true"
    max_ciclos = 1 if args.once else (args.max_ciclos if args.max_ciclos is not None else int(os.getenv("MAX_CICLOS") or ("1" if es_ci else "0")))

    session = crear_sesion_resiliente(f"TraderIABeta/{VERSION_BOT}")
    ciclo = 0
    try:
        while True:
            ciclo += 1
            estado_metas = cargar_estado_metas(cfg)
            cambio_tg = ""
            if not args.no_telegram:
                estado_metas, cambio_tg = revisar_comandos_telegram(session, cfg, estado_metas)

            orden_general = leer_orden_supervisor_general(cfg)
            paquete = ejecutar_jefe_auditor(session, cfg)
            res_trader = ejecutar_trader_ia(paquete, cfg, estado_metas, orden_general)
            excel_sync_ok = sincronizar_excel_desde_json(cfg, estado_metas, paquete, res_trader.get("traders_vivo") or {})
            escribir_supervisor_beta_status(cfg, estado_metas, paquete, res_trader, orden_general, excel_sync_ok)

            print(
                f"[{paquete.get('actualizado_art')}] Ciclo={ciclo} ID={paquete.get('id_ciclo')} "
                f"Sup={orden_general.get('estado')} Meta=${estado_metas.get('Meta_Semanal_USD')} "
                f"Topic={cfg.telegram_topic_id} Accion={res_trader.get('accion')}",
                flush=True,
            )
            if not args.no_telegram and (
                ciclo == 1
                or cfg.enviar_telegram_cada_ciclo
                or res_trader.get("accion") != "SIN_OPERACIONES"
                or bool(cambio_tg)
            ):
                enviar_telegram(
                    session,
                    cfg,
                    construir_mensaje_html(paquete, res_trader, estado_metas, orden_general, cfg, cambio_tg=cambio_tg),
                    ruta_excel=cfg.archivo_excel_respaldo,
                )
            if max_ciclos > 0 and ciclo >= max_ciclos:
                break
            time.sleep(cfg.intervalo_loop_seg)
    finally:
        session.close()


if __name__ == "__main__":
    main()
