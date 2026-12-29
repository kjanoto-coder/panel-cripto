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
from contextlib import contextmanager
from datetime import date, datetime, timedelta, timezone

socket.setdefaulttimeout(6.0)

# ==============================================================================
# AUTO-INSTALACIÓN BLINDADA DE DEPENDENCIAS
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
# CONFIGURACIÓN GLOBAL Y CONTRATO DE CADENA
# ==============================================================================
SCHEMA_VERSION_CONTRATO = "TACTICO_TO_PREEXP_V1"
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
LOCK_FILE = ".cazador_tactico.lock"

TTL_GANADORAS_HORAS = int(os.getenv("TTL_GANADORAS_HORAS", "72"))
MAX_DIAS_DESFASE_GANADORAS = int(os.getenv("MAX_DIAS_DESFASE_GANADORAS", "3"))
TTL_REPORTE_MINUTOS = int(os.getenv("TTL_REPORTE_MINUTOS", "60"))
POSTA_MAX_DIAS = int(os.getenv("POSTA_MAX_DIAS", "5"))
ROJO_MAX_DIAS = int(os.getenv("ROJO_MAX_DIAS", "2"))
ROJO_TARGET_EXIT_PCT = float(os.getenv("ROJO_TARGET_EXIT_PCT", "15.0"))
CUPO_FUERA_RADAR = int(os.getenv("CUPO_FUERA_RADAR", "15"))
CUPO_REPESCA = int(os.getenv("CUPO_REPESCA", "10"))
MAX_VERDES_DIA = int(os.getenv("MAX_VERDES_DIA", "20"))
MAX_PRECIO_SPOT = float(os.getenv("MAX_PRECIO_SPOT", "25.0"))
COOLDOWN_MENCION_CICLOS = int(os.getenv("COOLDOWN_MENCION_CICLOS", "12"))
COOLDOWN_HOJAS_DIAS = int(os.getenv("COOLDOWN_HOJAS_DIAS", "0"))
TOP_PASE_DIA = int(os.getenv("TOP_PASE_DIA", "12"))
VENTANA_MEMORIA_DIAS = int(os.getenv("VENTANA_MEMORIA_DIAS", "45"))
MAX_ANALISIS_LOTE = int(os.getenv("MAX_ANALISIS_LOTE", "80"))
MAX_POSTA_VERDE = int(os.getenv("MAX_POSTA_VERDE", "20"))
MAX_POSTA_AMARILLO = int(os.getenv("MAX_POSTA_AMARILLO", "15"))
MAX_POSTA_ROJO = int(os.getenv("MAX_POSTA_ROJO", "12"))
REQUIRE_SYNC_GANADORAS = os.getenv("REQUIRE_SYNC_GANADORAS", "0").strip() == "1"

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
    "CUPO_MAX_MODO2": 12,
    "STOP_OPTIMO_PCT": -7.5,
}

EXCLUDED_SYNTHETIC_B = {
    "SOXLB", "SOXSB", "SQQQB", "TQQQB", "AXTIB", "BABAB", "BMNRB", "BNCB",
    "BOTB", "BRKBB", "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB",
    "CRWVB", "CYPHB", "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB",
    "GLWB", "HOODB", "HPEB", "IBMB", "INTCB", "INTWB", "IRENB", "KORUB",
    "LITEB", "LLYB", "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB", "MUUB",
    "MVLLB", "NBISB", "NVDAB", "POPMARTB", "QNTB", "SKDDB", "SKHYB", "SNDKB",
    "SNXXB", "AVGOB", "BEB", "SECZB", "AGPUB", "USDEB", "SKUUB", "BBB",
    "ZHIPUB", "SHAZB", "ASTSB", "UVXYB", "STXB",
    # Agregados para espejo 100% con Pre-Explosión
    "QQQB", "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB", "AMZNB", "GOOGLB",
    "METAB", "MSFTB", "USARB",
}

EXCLUDED_FROZEN_DELISTED = {
    "CLV", "CREAM", "ELF", "ERN", "FLM", "HIFI", "HOOK", "KDA", "REN",
}

WHITELIST_BX_REALES = {
    "BNB", "BGB", "SCB", "TRB", "CKB", "FLUX", "GMX", "ZRX", "DYDX",
    "CFX", "STRAX", "BEAMX", "CVX", "POLYX",
}

EXCL_RADAR = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "BUSD", "USD1",
    "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG",
    "USDS", "PYUSD", "PAXG", "XAUT", "GBP", "TRY", "BRL", "ARS", "BTC", "ETH",
    "WBETH", "WSTETH", "STETH", "RETH", "CBETH", "WBTC", "CBBTC", "BNSOL",
    "SOL", "ADA", "XRP", "DOGE", "TRX", "SHIB", "AVAX", "LINK", "BNB", "DOT",
    "NEAR", "SUI", "PEPE", "UNI", "HBAR", "FIL", "XLM", "ATOM", "ICP", "AAVE",
    "LTC", "BCH", "ETC", "APT", "ARB", "OP", "INJ", "RENDER", "TON", "SEI",
    "TIA", "STX", "IMX", "VET", "ALGO", "GRT", "THETA", "FTM", "RUNE", "MKR",
    "LDO", "KAS", "TAO", "FET", "WIF", "BONK", "FLOKI", "ENA", "WLD", "ONDO",
    "JUP", "PYTH", "STRK", "ZK", "EIGEN",
    # Agregados para espejo 100% con Pre-Explosión
    "QNT", "COMP", "WETH",
} | EXCLUDED_FROZEN_DELISTED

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

HOJAS_REQUERIDAS_V6 = {
    "2_RADAR_ACTIVO_IA",
    "3_REGISTRO_MAESTRO",
}


def ahora_art():
    return datetime.now(TZ_ART)


@contextmanager
def file_lock(path=LOCK_FILE, timeout_s=30.0):
    start = time.time()
    fd = None
    locked = False
    try:
        import fcntl
        fd = os.open(path, os.O_CREAT | os.O_RDWR, 0o666)
        while True:
            try:
                fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
                locked = True
                break
            except BlockingIOError:
                if time.time() - start >= timeout_s:
                    raise TimeoutError(f"LockTimeout en {path}")
                time.sleep(0.25)
        yield
    except ImportError:
        while os.path.exists(path):
            if time.time() - start >= timeout_s:
                raise TimeoutError(f"LockTimeout en {path}")
            time.sleep(0.25)
        with open(path, "w", encoding="utf-8") as f:
            f.write(str(os.getpid()))
        locked = True
        yield
    finally:
        if locked:
            try:
                if fd is not None:
                    import fcntl
                    fcntl.flock(fd, fcntl.LOCK_UN)
                    os.close(fd)
                elif os.path.exists(path):
                    os.remove(path)
            except Exception:
                pass


def _hash_archivo_sha256(ruta: str) -> str:
    if not ruta or not os.path.exists(ruta):
        return ""
    h = hashlib.sha256()
    with open(ruta, "rb") as f:
        for bloque in iter(lambda: f.read(65536), b""):
            h.update(bloque)
    return h.hexdigest()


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
    return None


def _parsear_fecha_excel_o_hoy(val):
    parsed = _parsear_fecha_excel(val)
    return parsed if parsed is not None else ahora_art().date()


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


def es_ticker_excluido_spot(base):
    b = (base or "").strip().upper()
    if not b or not re.match(r"^[A-Z0-9]+$", b) or re.match(r"^\d+(\.\d+)?$", b):
        return True
    return b in EXCLUDED_SYNTHETIC_B or b in EXCL_RADAR


def es_token_accion_o_estancado(base, precio_f, cambio_f, vol_f, es_confluencia):
    b = (base or "").strip().upper()
    if b in EXCLUDED_SYNTHETIC_B or b in EXCL_RADAR:
        return True
    if re.match(r"^[A-Z]{2,7}[BX]$", b) and b not in WHITELIST_BX_REALES and precio_f >= 2.0:
        return True
    if precio_f >= MAX_PRECIO_SPOT:
        return True
    if not es_confluencia and abs(cambio_f) < 0.05 and vol_f < 2_500_000:
        return True
    return False


def _es_pase_preexplosion(item):
    est = int(item.get("estrellas", 1))
    if est == 3 and bool(item.get("graduada_hoy", False)):
        return True
    var_seq = item.get("var_seq_pct")
    if var_seq is None:
        var_seq = item.get("var_seq", 0.0)
    if est == 2 and float(item.get("vol_surge", 0.0)) >= 1.5 and float(var_seq or 0.0) >= 3.0:
        return True
    return False


# ==============================================================================
# VALIDACIÓN Y ESCRITURA ATÓMICA DE JSON
# ==============================================================================
def _guardar_json_atomico(ruta, data):
    payload = dict(data) if isinstance(data, dict) else {"data": data}
    now = ahora_art()
    payload["schema_version"] = SCHEMA_VERSION_CONTRATO
    payload["fecha_corte_art"] = now.strftime("%Y-%m-%d")
    payload["ts_epoch"] = int(now.timestamp())
    payload["corte_vivo_art"] = now.strftime("%Y-%m-%d %H:%M:%S ART")
    tmp = f"{ruta}.{os.getpid()}.tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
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


def cargar_json_auditado(ruta, max_age_horas=None, exigir_fecha_hoy=False):
    if not os.path.exists(ruta):
        return None, "MISSING"
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
        if not isinstance(data, dict):
            return None, "CORRUPT"
        hoy_iso = ahora_art().strftime("%Y-%m-%d")
        if exigir_fecha_hoy:
            f_doc = str(data.get("fecha_corte_art") or data.get("fecha") or "")[:10]
            if f_doc and f_doc != hoy_iso:
                return data, "STALE_DATE"
        if max_age_horas is not None:
            ts_ep = data.get("ts_epoch")
            if isinstance(ts_ep, (int, float)) and ts_ep > 0:
                age_h = (time.time() - float(ts_ep)) / 3600.0
                if age_h > max_age_horas:
                    return data, "STALE"
            else:
                mtime_h = (time.time() - os.path.getmtime(ruta)) / 3600.0
                if mtime_h > max_age_horas:
                    return data, "STALE"
        return data, "OK"
    except Exception as e:
        print(f"⚠️ JSON corrupto en {ruta}: {e}")
        return None, "CORRUPT"


# ==============================================================================
# CONEXIÓN BINANCE Y ANÁLISIS TÉCNICO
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
            dist_min_pct = round(((p_act - min_hist) / min_hist) * 100, 1) if min_hist > 0 else 0.0
            rango_hist = max_hist - min_hist
            pos_rango_pct = round(((p_act - min_hist) / rango_hist) * 100, 1) if rango_hist > 0 else 50.0
            caida_3d_pct = round(((c1d[-1] - c1d[-4]) / c1d[-4]) * 100, 2) if len(c1d) >= 4 and c1d[-4] > 0 else 0.0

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
    unicos = list(dict.fromkeys(simbolos))[:MAX_ANALISIS_LOTE]
    if not unicos:
        return resultados
    ex = ThreadPoolExecutor(max_workers=max_workers)
    fut_map = {ex.submit(analizar_historia_y_tecnico, sym): sym for sym in unicos}
    try:
        for fut in as_completed(fut_map, timeout=35):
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
# MEMORIA, CONFLUENCIA Y RECURRENCIA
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
    dg, estado = cargar_json_auditado(HISTORIAL_GANADORAS_FILE, max_age_horas=TTL_GANADORAS_HORAS)
    if estado in ("OK", "STALE") and isinstance(dg, dict):
        if estado == "STALE":
            print(f"⚠️ {HISTORIAL_GANADORAS_FILE} en estado STALE (>{TTL_GANADORAS_HORAS}h): se usa con aviso.")
        for sym, info in (dg.get("registro_verdes") or {}).items():
            if not isinstance(info, dict):
                continue
            tk = str(info.get("ticker") or (sym[:-4] if sym.endswith("USDT") else sym)).strip().upper()
            if tk and not re.match(r"^\d+(\.\d+)?$", tk) and not es_ticker_excluido_spot(tk):
                mapa_pre[tk] = {
                    "en_pre_explosion": True,
                    "ganadora_30d": True,
                    "fecha_verde": str(info.get("fecha_verde") or "")[:10],
                    "subida_real_pct": float(info.get("subida_real_pct") or 0.0),
                }
    elif estado == "CORRUPT":
        print(f"⚠️ {HISTORIAL_GANADORAS_FILE} corrupto: se conserva confluencia V6.")
    return mapa_pre, estado


def cargar_historial():
    hoy = ahora_art().strftime("%Y-%m-%d")
    base = {
        "fecha": hoy,
        "mencionadas": {},
        "resumen_dia": [],
        "verdes_hoy": [],
        "ultimo_envio_excel": "",
        "ultimo_excel_sha256": "",
        "posta": {},
        "graduadas_pre_explosion": {},
        "historial_completo": {},
    }
    data, estado = cargar_json_auditado(HISTORIAL_FILE)
    if estado == "OK" and isinstance(data, dict):
        base["ultimo_envio_excel"] = data.get("ultimo_envio_excel", "")
        base["ultimo_excel_sha256"] = data.get("ultimo_excel_sha256", "")
        base["historial_completo"] = data.get("historial_completo") if isinstance(data.get("historial_completo"), dict) else {}
        base["posta"] = data.get("posta") if isinstance(data.get("posta"), dict) else {}
        base["graduadas_pre_explosion"] = data.get("graduadas_pre_explosion") if isinstance(data.get("graduadas_pre_explosion"), dict) else {}
        if data.get("fecha") == hoy:
            base["mencionadas"] = data.get("mencionadas", {})
            base["resumen_dia"] = data.get("resumen_dia", [])
            base["verdes_hoy"] = data.get("verdes_hoy", []) if isinstance(data.get("verdes_hoy"), list) else []
    return base


def guardar_historial(historial):
    historial["fecha"] = ahora_art().strftime("%Y-%m-%d")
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


# ==============================================================================
# MOTOR PRINCIPAL: POSTA DE COLORES + FILTRO FUERA DEL RADAR + ROTACIÓN ROJO
# ==============================================================================
def ejecutar_posta_colores(tickers, activos, historial, mapa_pre, rep_excel=None, t0=0.0):
    menc = historial.get("mencionadas", {})
    for sym in list(menc.keys()):
        menc[sym] -= 1
        if menc[sym] <= 0:
            del menc[sym]

    verdes_hoy = list(dict.fromkeys(historial.get("verdes_hoy") or []))
    verdes_hoy_set = set(verdes_hoy)

    hist_comp = historial.get("historial_completo", {})
    rep_json = Counter(
        str(r.get("ticker") or "").strip().upper()
        for r in hist_comp.values()
        if r.get("ticker") and not es_ticker_excluido_spot(str(r.get("ticker")))
    )
    rep_map = Counter(rep_excel or {})
    for tk, cnt in rep_json.items():
        rep_map[tk] = max(rep_map[tk], cnt)

    mapa = {}
    cand = []
    btc_ref = None
    for t in tickers:
        sym = t.get("symbol", "")
        if sym == "BTCUSDT":
            try:
                btc_ref = float(t["lastPrice"])
            except Exception:
                pass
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
            if sym not in menc and sym not in verdes_hoy_set and (
                (0.0000001 <= p < MAX_PRECIO_SPOT and 300_000 <= vol <= 120_000_000 and -6.5 <= chg <= 16.0)
                or (es_con and p < MAX_PRECIO_SPOT and 50_000 <= vol <= 300_000_000 and -10.0 <= chg <= 25.0)
            ):
                cand.append(it)
        except Exception:
            continue

    hoy_date = ahora_art().date()
    hoy_iso = hoy_date.strftime("%Y-%m-%d")
    hoy_corta = hoy_date.strftime("%d/%m")

    posta = historial.get("posta", {})
    for sym_old in list(posta.keys()):
        info_old = posta[sym_old]
        if sym_old.endswith("USDT"):
            base_old = sym_old[:-4]
            p_chk = float(info_old.get("precio_actual") or info_old.get("precio_inicio") or 0.0)
            if es_ticker_excluido_spot(base_old) or p_chk >= MAX_PRECIO_SPOT:
                del posta[sym_old]
                continue
        etapa_old = int(info_old.get("etapa", 1))
        f_ini_old = _parsear_fecha_excel_o_hoy(info_old.get("fecha_iso") or hoy_iso)
        f_grad_old = _parsear_fecha_excel_o_hoy(
            info_old.get("fecha_graduacion_rojo") or info_old.get("fecha_iso") or hoy_iso
        )
        p_ini_old = float(info_old.get("precio_inicio") or 0.0)
        mkt_old = mapa.get(sym_old)
        if mkt_old and p_ini_old > 0:
            var_old = ((float(mkt_old["precio_f"]) - p_ini_old) / p_ini_old) * 100.0
        else:
            var_old = float(info_old.get("var_seq") or 0.0)

        if etapa_old < 3 and (hoy_date - f_ini_old).days > POSTA_MAX_DIAS:
            del posta[sym_old]
            continue
        if etapa_old >= 3 and (
            (hoy_date - f_grad_old).days >= ROJO_MAX_DIAS
            or var_old >= ROJO_TARGET_EXIT_PCT
        ):
            del posta[sym_old]
            continue

    for et_cap, max_cap in ((1, MAX_POSTA_VERDE), (2, MAX_POSTA_AMARILLO), (3, MAX_POSTA_ROJO)):
        syms_et = [s for s, d in posta.items() if int(d.get("etapa", 1)) == et_cap]
        if len(syms_et) > max_cap:
            syms_et.sort(
                key=lambda s: (
                    str(posta[s].get("fecha_graduacion_rojo") if et_cap == 3 else posta[s].get("fecha_iso") or ""),
                    float(posta[s].get("var_seq") or 0.0),
                ),
                reverse=True,
            )
            for s_drop in syms_et[max_cap:]:
                del posta[s_drop]

    alertas = []
    posta_ordenadas = sorted(
        [s for s in posta.keys() if s in mapa],
        key=lambda s: (int(posta[s].get("etapa", 1)), float(posta[s].get("var_seq", 0.0))),
        reverse=True,
    )[: (MAX_POSTA_VERDE + MAX_POSTA_AMARILLO + MAX_POSTA_ROJO)]

    cupo_restante_hoy = max(0, MAX_VERDES_DIA - len(verdes_hoy_set))

    cand_nuevas = sorted(
        [x for x in cand if not x["es_repesca"] and rep_map.get(x["base"], 0) == 0],
        key=lambda x: x["presion"],
        reverse=True,
    )[:CUPO_FUERA_RADAR]

    cand_repesca = sorted(
        [x for x in cand if x["es_repesca"] or rep_map.get(x["base"], 0) > 0],
        key=lambda x: x["presion"],
        reverse=True,
    )[:CUPO_REPESCA]

    cand_ord = cand_nuevas + cand_repesca
    simbolos_a_analizar = posta_ordenadas + (
        [it["symbol"] for it in cand_ord if it["symbol"] not in posta] if cupo_restante_hoy > 0 else []
    )
    tec_cache = analizar_lote_paralelo(simbolos_a_analizar, max_workers=8)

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
            f_ini_d = _parsear_fecha_excel_o_hoy(info.get("fecha_iso") or hoy_iso)
            dias_a_roja = max(0, (hoy_date - f_ini_d).days)
            es_comp = dias_a_roja <= 1
            info["es_roja_comprimida"] = es_comp
            etiqueta_roja = f"ROJA COMPRIMIDA ({dias_a_roja}d desde VERDE)" if es_comp else f"ROJA GRADUADA ({dias_a_roja}d desde VERDE)"
            info["motivo_pase"] = etiqueta_roja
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
                    "motivo": f"{etiqueta_roja} ({var_seq:+.1f}% vs base) ➔ Pre-Explosión Verde",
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
            "last_seen_iso": hoy_iso,
            "tec": tec,
        })
        posta[sym] = info

    verdes_fmt = []
    if cupo_restante_hoy > 0:
        limite_esta_corrida = min(LEYES_CONFIG["TOP_FINAL_VERDE"], cupo_restante_hoy)
        for it in cand_ord:
            sym, base = it["symbol"], it["base"]
            if sym in posta or sym in verdes_hoy_set:
                continue
            tec = tec_cache.get(sym) or {"ok": False}
            if not tec["ok"] or tec.get("estructura_1d") == "Caída Libre 1d":
                continue
            rep_ef = rep_map.get(base, 0) + 1
            en_conf = base in mapa_pre
            conv_h = _conv_historica_estimada(rep_ef, 1, en_conf)
            tag_origen = "FUERA DEL RADAR" if (not it["es_repesca"] and rep_map.get(base, 0) == 0) else "REPESCA"
            posta[sym] = {
                "symbol": sym,
                "base": base,
                "fecha_iso": hoy_iso,
                "last_seen_iso": hoy_iso,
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
                "es_roja_comprimida": False,
                "rep_efectiva": rep_ef,
                "en_confluencia": en_conf,
                "motivo": f"[{tag_origen}] Setup limpio en {tec['estructura_1d']} ({tec['fib_tag']})",
                "tec": tec,
                "alerta_a2": False,
                "alerta_a3": False,
            }
            menc[sym] = COOLDOWN_MENCION_CICLOS
            verdes_hoy.append(sym)
            verdes_hoy_set.add(sym)
            verdes_fmt.append({
                "symbol": sym,
                "base": base,
                "estrellas": 1,
                "probabilidad_pct": tec["probabilidad_pct"],
                "conv_hist": conv_h,
                "rep_efectiva": rep_ef,
                "en_confluencia": en_conf,
                "es_roja_comprimida": False,
                "precio_inicio": it["precio_f"],
                "precio_f": it["precio_f"],
                "cambio_f": it["cambio_f"],
                "var_seq": 0.0,
                "vol_surge": tec.get("vol_surge", 1.0),
                "fecha_corta": hoy_corta,
                "fecha_iso": hoy_iso,
                "motivo_ia": f"[{tag_origen}] Setup limpio en {tec['estructura_1d']} ({tec['fib_tag']})",
                "var_1h": tec["var_1h"],
                "rsi_1h": tec["rsi_1h"],
                "estructura_1d": tec["estructura_1d"],
                "fib_tag": tec["fib_tag"],
            })
            if len(verdes_fmt) >= limite_esta_corrida:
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
        f_grad_iso = str(d.get("fecha_graduacion_rojo") or d.get("fecha_iso") or hoy_iso)[:10]
        graduada_hoy = et == 3 and f_grad_iso == hoy_iso
        es_comp = bool(d.get("es_roja_comprimida", False))

        item_p = {
            "symbol": sym,
            "base": sym[:-4],
            "estrellas": et,
            "probabilidad_pct": prob_it,
            "conv_hist": float(d.get("conv_hist", _conv_historica_estimada(rep_ef, et, en_conf))),
            "rep_efectiva": rep_ef,
            "en_confluencia": en_conf,
            "graduada_hoy": graduada_hoy,
            "es_roja_comprimida": es_comp,
            "fecha_graduacion_rojo": f_grad_iso if et == 3 else "",
            "vio_verde": bool(d.get("vio_verde", True)),
            "vio_amarillo": bool(d.get("vio_amarillo", et >= 2)),
            "precio_inicio": p_ini_it,
            "precio_f": p_act_it,
            "cambio_f": float(mkt["cambio_f"]),
            "var_seq": var_seq_it,
            "vol_surge": float(tec.get("vol_surge", 1.0)),
            "fecha_corta": d.get("fecha_corta", hoy_corta),
            "fecha_iso": d.get("fecha_iso", hoy_iso),
            "motivo_ia": d.get("motivo_pase") or d.get("motivo") or f"Setup en {tec.get('estructura_1d', '1d')}",
            "var_1h": tec.get("var_1h", 0.0),
            "rsi_1h": tec.get("rsi_1h", 50.0),
            "estructura_1d": tec.get("estructura_1d", "1d"),
            "fib_tag": tec.get("fib_tag", "Fib N/D"),
        }
        if et == 2:
            amarillas_fmt.append(item_p)
        elif et == 3:
            rojas_fmt.append(item_p)

    rojas_fmt.sort(
        key=lambda x: (
            1 if x.get("graduada_hoy") else 0,
            1 if x.get("es_roja_comprimida") else 0,
            str(x.get("fecha_graduacion_rojo") or x.get("fecha_iso") or ""),
            int(x.get("probabilidad_pct") or 0),
        ),
        reverse=True,
    )
    amarillas_fmt.sort(
        key=lambda x: (float(x.get("vol_surge", 0.0)), float(x.get("var_seq", 0.0))),
        reverse=True,
    )

    historial["mencionadas"] = menc
    historial["verdes_hoy"] = verdes_hoy
    historial["posta"] = posta
    guardar_historial(historial)
    dictamen = (
        f"Ciclo Cazador Táctico blindado (SPOT PURO <${MAX_PRECIO_SPOT:g}): cupo VERDE {len(verdes_hoy_set)}/{MAX_VERDES_DIA}, "
        "prioridad nuevas fuera del radar, etiqueta ROJA COMPRIMIDA y pase limpio a Pre-Explosión."
    )
    return (
        {
            "ROJO": rojas_fmt[:MAX_POSTA_ROJO],
            "AMARILLO": amarillas_fmt[:MAX_POSTA_AMARILLO],
            "VERDE": verdes_fmt,
        },
        historial,
        dictamen,
        alertas,
        mapa,
        btc_ref,
    )


def actualizar_historial_completo_tactico(historial, mapa_mkt, mapa_pre, grupos):
    hist_comp = historial.setdefault("historial_completo", {})
    hoy_iso = ahora_art().strftime("%Y-%m-%d")

    for grp in ("ROJO", "AMARILLO", "VERDE"):
        for it in grupos.get(grp, []):
            sym = it["symbol"]
            base = str(it.get("base", sym[:-4])).strip().upper()
            if es_ticker_excluido_spot(base):
                continue
            p_ini = float(it.get("precio_inicio") or it.get("precio_f") or 0.0)
            p_act = float(it.get("precio_f") or p_ini)
            if p_ini <= 0 or p_ini >= MAX_PRECIO_SPOT:
                continue

            if grp == "ROJO" and not it.get("graduada_hoy"):
                f_ref = str(it.get("fecha_graduacion_rojo") or it.get("fecha_iso") or hoy_iso)[:10]
                key_orig = f"{sym}_{f_ref}"
                if key_orig in hist_comp:
                    prev = hist_comp[key_orig]
                    p_base = float(prev.get("precio_inicio") or p_ini)
                    var_act = round(((p_act - p_base) / p_base) * 100, 2) if p_base > 0 else 0.0
                    max_g = max(float(prev.get("max_gain_pct") or 0.0), max(0.0, var_act))
                    max_dd = min(float(prev.get("max_dd_pct") or 0.0), min(0.0, var_act))
                    prev["precio_actual"] = p_act
                    prev["precio_max"] = max(float(prev.get("precio_max") or p_base), p_base, p_act)
                    prev["precio_min"] = min(float(prev.get("precio_min") or p_base), p_base, p_act if p_act > 0 else p_base)
                    prev["max_gain_pct"] = max_g
                    prev["max_dd_pct"] = max_dd
                    prev["resultado_real"] = (
                        "GANADORA_OBJETIVO (>=+10%)" if max_g >= 10.0
                        else ("REBOTE_EXITOSO (>=+8%)" if max_g >= 8.0 else "EN_MADURACION (<=3d)")
                    )
                continue

            key = f"{sym}_{hoy_iso}"
            et_max = 3 if grp == "ROJO" else (2 if grp == "AMARILLO" else 1)
            if et_max == 3 and it.get("es_roja_comprimida"):
                et_lbl = "3⭐⭐⭐ ROJA COMPRIMIDA"
            elif et_max == 3:
                et_lbl = "3⭐⭐⭐ ROJO CERTIFICADO"
            else:
                et_lbl = "2⭐⭐ AMARILLO" if et_max == 2 else "1⭐ VERDE"
            prev = hist_comp.get(key, {})
            p_ini_final = float(prev.get("precio_inicio") or 0.0) or p_ini
            var_act = round(((p_act - p_ini_final) / p_ini_final) * 100, 2) if p_ini_final > 0 else 0.0
            max_g = max(float(prev.get("max_gain_pct") or 0.0), max(0.0, var_act))
            max_dd = min(float(prev.get("max_dd_pct") or 0.0), min(0.0, var_act))
            pasa_pre_exp = bool(prev.get("pasa_pre_exp", False)) or _es_pase_preexplosion(it)

            hist_comp[key] = {
                "id": key,
                "symbol": sym,
                "ticker": base,
                "fecha_deteccion": hoy_iso,
                "fecha_inicio_posta": str(it.get("fecha_iso") or hoy_iso)[:10],
                "etapa_max": max(int(prev.get("etapa_max", 1)), et_max),
                "etiqueta_etapa": et_lbl,
                "vio_verde": bool(it.get("vio_verde", True)),
                "vio_amarillo": bool(it.get("vio_amarillo", et_max >= 2)),
                "es_roja_comprimida": bool(it.get("es_roja_comprimida", False)),
                "pasa_pre_exp": pasa_pre_exp,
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
                    "GANADORA_OBJETIVO (>=+10%)" if max_g >= 10.0
                    else ("REBOTE_EXITOSO (>=+8%)" if max_g >= 8.0 else "EN_MADURACION (<=3d)")
                ),
                "origen_dato": "Bot Cazador Táctico",
                "motivo": it.get("motivo_ia") or "",
            }
    guardar_historial(historial)
    return hist_comp


# ==============================================================================
# SANEAMIENTO, DEDUPLICACIÓN Y SINCRONIZACIÓN TOTAL (HOJAS 1, 4, 5, 6, 7, 8, 9, 10)
# ==============================================================================
def _ultima_fila_real(ws, col_idx=2, start_row=5):
    for r in range(ws.max_row, start_row - 1, -1):
        if ws.cell(r, col_idx).value not in (None, ""):
            return r
    return start_row - 1


def _sanear_y_deduplicar_maestro(ws3):
    last_r3 = _ultima_fila_real(ws3, col_idx=6, start_row=5)
    mejores = {}

    for row in ws3.iter_rows(min_row=5, max_row=last_r3, min_col=1, max_col=37, values_only=True):
        fv, mon_v, cat_v, p_ini_v, p_max_v = row[1], row[5], row[6], row[8], row[13]
        if not mon_v or fv is None:
            continue
        mon = str(mon_v).strip().upper()
        if es_ticker_excluido_spot(mon):
            continue
        if re.match(r"^[A-Z]{2,7}[BX]$", mon) and mon not in WHITELIST_BX_REALES:
            try:
                if float(p_ini_v or 0.0) >= 2.0:
                    continue
            except (TypeError, ValueError):
                continue
        try:
            p_ini = float(p_ini_v or 0.0)
            p_max = float(p_max_v or p_ini)
        except (TypeError, ValueError):
            continue
        if p_ini <= 0 or p_ini >= MAX_PRECIO_SPOT:
            continue

        f_s = fv.strftime("%Y-%m-%d") if hasattr(fv, "strftime") else str(fv)[:10]
        cat = str(cat_v or "").strip().upper()
        clave = (f_s, mon, cat)
        prev = mejores.get(clave)
        if prev is None or p_max > prev[0]:
            fila_limpia = list(row)
            if not fila_limpia[23]:
                sub_pct = ((p_max - p_ini) / p_ini) * 100.0 if p_ini > 0 else 0.0
                fila_limpia[23] = (
                    "GANADORA_OBJETIVO (>=+10%)" if sub_pct >= 10.0
                    else ("REBOTE_EXITOSO (>=+8%)" if sub_pct >= 8.0 else "EN_MADURACION (<=3d)")
                )
            mejores[clave] = (p_max, fila_limpia)

    ordenadas = sorted(mejores.items(), key=lambda kv: (kv[0][0], kv[0][1], kv[0][2]))
    for idx, (_, (_, vals)) in enumerate(ordenadas, start=1):
        rr = 4 + idx
        vals[0] = idx
        for ci, v in enumerate(vals, start=1):
            ws3.cell(rr, ci, v)
        ws3.cell(rr, 15, f"=IF(I{rr}>0,(N{rr}-I{rr})/I{rr},0)")

    nuevo_last_r3 = 4 + len(ordenadas)
    for rr in range(nuevo_last_r3 + 1, last_r3 + 1):
        for ci in range(1, 38):
            ws3.cell(rr, ci).value = None
    print(f"🧹 3_REGISTRO_MAESTRO saneado: {max(0, last_r3 - 4)} -> {len(ordenadas)} filas únicas.")
    return nuevo_last_r3


def _actualizar_textos_y_hoja_10(wb, ws3, last_r3):
    total_unicas = max(0, last_r3 - 4)
    if "1_RESUMEN_MENSUAL_IA" in wb.sheetnames:
        wb["1_RESUMEN_MENSUAL_IA"]["A2"] = (
            f"Consolidación automática de '3_REGISTRO_MAESTRO' ({total_unicas:,} señales únicas SPOT puras). "
            "Cambiá el período en B4 para inspeccionar cualquier mes en tiempo real."
        )
    if "5_AUDITORIA_SETUPS" in wb.sheetnames:
        wb["5_AUDITORIA_SETUPS"]["A2"] = (
            f"Combina la calibración oficial del bot (Tabla 1) con el conteo dinámico en vivo "
            f"sobre las {total_unicas:,} señales limpias del Registro Maestro (Tabla 2)."
        )

    if "7_SEGUIMIENTO_GRADUADAS_30D" in wb.sheetnames:
        ws7 = wb["7_SEGUIMIENTO_GRADUADAS_30D"]
        last_r7 = _ultima_fila_real(ws7, col_idx=2, start_row=5)
        filas_ok = []
        for row in ws7.iter_rows(min_row=5, max_row=last_r7, min_col=1, max_col=14, values_only=True):
            mon = str(row[1] or "").strip().upper()
            if not mon or es_ticker_excluido_spot(mon):
                continue
            if re.match(r"^[A-Z]{2,7}[BX]$", mon) and mon not in WHITELIST_BX_REALES:
                continue
            filas_ok.append(list(row))
        for idx, vals in enumerate(filas_ok, start=1):
            rr = 4 + idx
            vals[0] = idx
            for ci, v in enumerate(vals, start=1):
                ws7.cell(rr, ci, v)
        for rr in range(5 + len(filas_ok), last_r7 + 1):
            for ci in range(1, 15):
                ws7.cell(rr, ci).value = None

    if "10_VERDES_TRANSITO_LENTO" in wb.sheetnames:
        ws10 = wb["10_VERDES_TRANSITO_LENTO"]
        hoy_d = ahora_art().date()
        tot_t1 = gan_t1 = trans_t1 = venc_t1 = 0
        vistos_m = {}
        for row in ws3.iter_rows(min_row=5, max_row=last_r3, min_col=2, max_col=14, values_only=True):
            fv, mon_v, cat_v, p_ini_v, p_max_v = row[0], row[4], row[5], row[7], row[12]
            if not mon_v or fv is None:
                continue
            mon = str(mon_v).strip().upper()
            f_dt = _parsear_fecha_excel_o_hoy(fv)
            cat = str(cat_v or "").strip().upper()
            p_ini = float(p_ini_v or 0.0) if isinstance(p_ini_v, (int, float)) else 0.0
            p_max = float(p_max_v or p_ini) if isinstance(p_max_v, (int, float)) else p_ini
            d = vistos_m.setdefault(mon, {"v": False, "a": False, "r": False, "f_ini": f_dt, "sub": 0.0})
            if "VERDE" in cat:
                d["v"] = True
            elif "AMARILL" in cat:
                d["a"] = True
            elif "ROJ" in cat:
                d["r"] = True
            if f_dt < d["f_ini"]:
                d["f_ini"] = f_dt
            if p_ini > 0:
                d["sub"] = max(d["sub"], (p_max - p_ini) / p_ini)

        for d in vistos_m.values():
            if d["v"] and d["a"] and d["r"]:
                tot_t1 += 1
                if d["sub"] >= 0.08:
                    gan_t1 += 1
                elif (hoy_d - d["f_ini"]).days > 45:
                    venc_t1 += 1
                else:
                    trans_t1 += 1

        cerradas = gan_t1 + venc_t1
        ws10.cell(6, 2, tot_t1)
        ws10.cell(6, 3, gan_t1)
        ws10.cell(6, 4, trans_t1)
        ws10.cell(6, 5, venc_t1)
        ws10.cell(6, 7, (gan_t1 / cerradas) if cerradas > 0 else 0.0).number_format = "0.0%"
        ws10.cell(6, 8, (gan_t1 / tot_t1) if tot_t1 > 0 else 0.0).number_format = "0.0%"


def _actualizar_rangos_formulas_maestro(wb, last_r3):
    patron = re.compile(r"('3_REGISTRO_MAESTRO'!\$[A-Z]+\$5:\$[A-Z]+\$)\d+")
    for nombre_hoja in ("1_RESUMEN_MENSUAL_IA", "6_FILTRO_POTENCIAL_VERDE"):
        if nombre_hoja not in wb.sheetnames:
            continue
        ws = wb[nombre_hoja]
        for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                val = cell.value
                if isinstance(val, str) and val.startswith("=") and "3_REGISTRO_MAESTRO" in val:
                    nuevo = patron.sub(lambda m: f"{m.group(1)}{last_r3}", val)
                    if nuevo != val:
                        cell.value = nuevo


def _actualizar_hoja_4_ranking_monedas(wb, ws3, last_r3):
    if "4_RANKING_MONEDAS" not in wb.sheetnames:
        return
    ws4 = wb["4_RANKING_MONEDAS"]
    periodo_b4 = ""
    if "1_RESUMEN_MENSUAL_IA" in wb.sheetnames:
        periodo_b4 = str(wb["1_RESUMEN_MENSUAL_IA"]["B4"].value or "").strip()[:7]
    if not periodo_b4:
        periodo_b4 = ahora_art().strftime("%Y-%m")

    stats = {}
    for row in ws3.iter_rows(min_row=5, max_row=last_r3, min_col=2, max_col=7, values_only=True):
        f_val, per_val, _, _, mon_val, cat_val = row
        if not mon_val:
            continue
        mon = str(mon_val).strip().upper()
        if not mon or es_ticker_excluido_spot(mon):
            continue
        f_dt = _parsear_fecha_excel_o_hoy(f_val)
        f_s = f_dt.strftime("%Y-%m-%d")
        per_s = str(per_val or f_s[:7]).strip()[:7]
        cat = str(cat_val or "").strip().upper()

        st = stats.setdefault(mon, {
            "tot": 0, "per": 0, "v": 0, "a": 0, "r": 0, "min_f": f_dt, "max_f": f_dt
        })
        st["tot"] += 1
        if per_s == periodo_b4:
            st["per"] += 1
        if "VERDE" in cat:
            st["v"] += 1
        elif "AMARILL" in cat:
            st["a"] += 1
        elif "ROJ" in cat:
            st["r"] += 1
        if f_dt < st["min_f"]:
            st["min_f"] = f_dt
        if f_dt > st["max_f"]:
            st["max_f"] = f_dt

    orden = sorted(stats.items(), key=lambda kv: (-kv[1]["tot"], kv[0]))
    for idx, (mon, st) in enumerate(orden, 1):
        rr = 4 + idx
        pct_v = (st["v"] / st["tot"]) if st["tot"] > 0 else 0.0
        ws4.cell(rr, 1, idx)
        ws4.cell(rr, 2, mon)
        ws4.cell(rr, 3, st["tot"])
        ws4.cell(rr, 4, st["per"])
        ws4.cell(rr, 5, st["v"])
        ws4.cell(rr, 6, st["a"])
        ws4.cell(rr, 7, st["r"])
        ws4.cell(rr, 8, pct_v).number_format = "0.00%"
        ws4.cell(rr, 9, datetime.combine(st["min_f"], datetime.min.time())).number_format = "yyyy-mm-dd"
        ws4.cell(rr, 10, datetime.combine(st["max_f"], datetime.min.time())).number_format = "yyyy-mm-dd"

    for rr in range(5 + len(orden), ws4.max_row + 1):
        for cc in range(1, 11):
            ws4.cell(rr, cc).value = None


def _actualizar_hoja_7_graduadas(wb, ws3, last_r3):
    if "7_SEGUIMIENTO_GRADUADAS_30D" not in wb.sheetnames:
        return
    ws7 = wb["7_SEGUIMIENTO_GRADUADAS_30D"]
    existentes = {}
    last_r7 = _ultima_fila_real(ws7, col_idx=2, start_row=5)
    for r in range(5, last_r7 + 1):
        mon = str(ws7.cell(r, 2).value or "").strip().upper()
        if mon:
            existentes[mon] = r

    por_mon = {}
    for row in ws3.iter_rows(min_row=5, max_row=last_r3, min_col=2, max_col=14, values_only=True):
        f_val, mon_val, cat_val, p_ini_v, p_max_v = row[0], row[4], row[5], row[7], row[12]
        if not mon_val or f_val is None:
            continue
        mon = str(mon_val).strip().upper()
        if not mon or es_ticker_excluido_spot(mon):
            continue
        f_dt = _parsear_fecha_excel_o_hoy(f_val)
        f_s = f_dt.strftime("%Y-%m-%d")
        cat = str(cat_val or "").strip().upper()
        try:
            p_ini = float(p_ini_v or 0.0)
            p_max = float(p_max_v or p_ini)
        except (TypeError, ValueError):
            p_ini, p_max = 0.0, 0.0
        if p_ini <= 0 or p_ini >= MAX_PRECIO_SPOT:
            continue

        d = por_mon.setdefault(mon, {
            "f_ini": f_s, "p_ini": p_ini, "f_grad": "", "p_grad": 0.0,
            "p_max": max(p_ini, p_max), "f_max": f_s,
            "v": False, "a": False, "r": False,
        })
        if f_s < d["f_ini"]:
            d["f_ini"] = f_s
            d["p_ini"] = p_ini
        if "VERDE" in cat:
            d["v"] = True
        elif "AMARILL" in cat:
            d["a"] = True
        elif "ROJ" in cat:
            if not d["r"] or f_s < d["f_grad"]:
                d["f_grad"] = f_s
                d["p_grad"] = p_ini
            d["r"] = True
        if p_max > d["p_max"]:
            d["p_max"] = p_max
            d["f_max"] = f_s

    for mon, d in sorted(por_mon.items(), key=lambda kv: (kv[1]["f_grad"] or "9999-99-99", kv[0])):
        if not d["r"]:
            continue
        tres_col = "SI (🟢->🟡->🔴)" if (d["v"] and d["a"] and d["r"]) else ("PARCIAL (🟡->🔴)" if d["a"] else "PARCIAL (🔴)")
        sub_pct = ((d["p_max"] - d["p_ini"]) / d["p_ini"]) * 100.0 if d["p_ini"] > 0 else 0.0
        if sub_pct >= 10.0:
            estado_txt = f"🏆 OBJETIVO LOGRADO ({sub_pct:+.1f}% >= +10%)"
        elif sub_pct >= 8.0:
            estado_txt = f"✅ REBOTE EXITOSO ({sub_pct:+.1f}% >= +8%)"
        else:
            estado_txt = f"⏳ EN SEGUIMIENTO ({sub_pct:+.1f}%)"

        if mon in existentes:
            rr = existentes[mon]
            p_max_prev = float(ws7.cell(rr, 10).value or 0.0) if isinstance(ws7.cell(rr, 10).value, (int, float)) else 0.0
            if d["p_max"] > p_max_prev:
                ws7.cell(rr, 10, d["p_max"])
                p_det = float(ws7.cell(rr, 4).value or d["p_ini"])
                sub_upd = ((d["p_max"] - p_det) / p_det) * 100.0 if p_det > 0 else sub_pct
                if sub_upd >= 10.0:
                    ws7.cell(rr, 14, f"🏆 OBJETIVO LOGRADO ({sub_upd:+.1f}% >= +10%)")
                elif sub_upd >= 8.0:
                    ws7.cell(rr, 14, f"✅ REBOTE EXITOSO ({sub_upd:+.1f}% >= +8%)")
            ws7.cell(rr, 8, tres_col)
            ws7.cell(rr, 11, f"=IF(D{rr}>0,(J{rr}-D{rr})/D{rr},0)").number_format = "0.0%"
            ws7.cell(rr, 13, f"=ROUND(L{rr}/24,1)")
        else:
            last_r7 += 1
            rr = last_r7
            d_ini = _parsear_fecha_excel_o_hoy(d["f_ini"])
            d_max = _parsear_fecha_excel_o_hoy(d["f_max"])
            horas = max(0, (d_max - d_ini).days * 24)
            ws7.cell(rr, 1, rr - 4)
            ws7.cell(rr, 2, mon)
            ws7.cell(rr, 3, d["f_ini"])
            ws7.cell(rr, 4, d["p_ini"])
            ws7.cell(rr, 5, d["f_grad"])
            ws7.cell(rr, 6, d["p_grad"] or d["p_ini"])
            ws7.cell(rr, 7, 0.94).number_format = "0.0%"
            ws7.cell(rr, 8, tres_col)
            ws7.cell(rr, 9, "✅ SÍ ➔ PRE-EXPLOSIÓN (ETAPA VERDE)")
            ws7.cell(rr, 10, d["p_max"])
            ws7.cell(rr, 11, f"=IF(D{rr}>0,(J{rr}-D{rr})/D{rr},0)").number_format = "0.0%"
            ws7.cell(rr, 12, horas)
            ws7.cell(rr, 13, f"=ROUND(L{rr}/24,1)")
            ws7.cell(rr, 14, estado_txt)
            existentes[mon] = rr


def _actualizar_hoja_8_escapadas(wb, ws3, last_r3):
    if "8_AUDITORIA_ESCAPADAS" not in wb.sheetnames:
        return
    ws8 = wb["8_AUDITORIA_ESCAPADAS"]
    filas_esc = []
    vistas = set()

    for row in ws3.iter_rows(min_row=5, max_row=last_r3, min_col=2, max_col=35, values_only=True):
        f_val, mon_val, p_ini_v, p_max_v = row[0], row[4], row[7], row[12]
        conf_val = row[33] if len(row) > 33 else ""
        if not mon_val or f_val is None:
            continue
        mon = str(mon_val).strip().upper()
        if not mon or es_ticker_excluido_spot(mon):
            continue
        f_s = _parsear_fecha_excel_o_hoy(f_val).strftime("%Y-%m-%d")
        try:
            p_ini = float(p_ini_v or 0.0)
            p_max = float(p_max_v or p_ini)
        except (TypeError, ValueError):
            continue
        if p_ini <= 0 or p_max < p_ini:
            continue
        gan_dec = (p_max - p_ini) / p_ini
        if gan_dec < 0.08:
            continue
        clave = (f_s, mon)
        if clave in vistas:
            continue
        vistas.add(clave)
        conf_txt = str(conf_val or "").upper()
        es_conf = "SÍ" if ("SÍ" in conf_txt or "SI" in conf_txt) else "NO"
        res_txt = "GANADORA_OBJETIVO (>=+10%)" if gan_dec >= 0.10 else "REBOTE_EXITOSO (>=+8%)"
        filas_esc.append((f_s, gan_dec, mon, p_ini, p_max, es_conf, res_txt))

    filas_esc.sort(key=lambda x: (x[0], x[1]), reverse=True)
    for idx, (f_s, gan_dec, mon, p_ini, p_max, es_conf, res_txt) in enumerate(filas_esc, 5):
        ws8.cell(idx, 1, mon)
        ws8.cell(idx, 2, f_s)
        ws8.cell(idx, 3, p_ini)
        ws8.cell(idx, 4, p_max)
        ws8.cell(idx, 5, gan_dec).number_format = "0.00%"
        ws8.cell(idx, 6, es_conf)
        ws8.cell(idx, 7, res_txt)

    for rr in range(5 + len(filas_esc), ws8.max_row + 1):
        for cc in range(1, 8):
            ws8.cell(rr, cc).value = None


def _actualizar_hoja_9_registro_diario(wb, ws3, last_r3):
    if "9_REGISTRO_DIARIO_HISTORICO" not in wb.sheetnames:
        return
    ws9 = wb["9_REGISTRO_DIARIO_HISTORICO"]
    dias = {}
    for row in ws3.iter_rows(min_row=5, max_row=last_r3, min_col=2, max_col=14, values_only=True):
        f_val, mon_val, cat_val, p_ini_v, p_max_v = row[0], row[4], row[5], row[7], row[12]
        if not mon_val or f_val is None:
            continue
        mon = str(mon_val).strip().upper()
        if not mon or es_ticker_excluido_spot(mon):
            continue
        f_dt = _parsear_fecha_excel_o_hoy(f_val)
        f_s = f_dt.strftime("%Y-%m-%d")
        cat = str(cat_val or "").strip().upper()
        try:
            p_ini = float(p_ini_v or 0.0)
            p_max = float(p_max_v or p_ini)
        except (TypeError, ValueError):
            p_ini, p_max = 0.0, 0.0
        sub_pct = ((p_max - p_ini) / p_ini) * 100.0 if p_ini > 0 and p_max >= p_ini else 0.0

        d = dias.setdefault(f_s, {
            "f_dt": f_dt, "tot": 0, "v": 0, "a": 0, "r": 0,
            "reb8": 0, "gan10": 0, "rojas": [], "top": {}
        })
        d["tot"] += 1
        if "VERDE" in cat:
            d["v"] += 1
        elif "AMARILL" in cat:
            d["a"] += 1
        elif "ROJ" in cat:
            d["r"] += 1
            if mon not in d["rojas"]:
                d["rojas"].append(mon)
        if sub_pct >= 8.0:
            d["reb8"] += 1
        if sub_pct >= 10.0:
            d["gan10"] += 1
        if sub_pct > d["top"].get(mon, -999.0):
            d["top"][mon] = sub_pct

    fechas_desc = sorted(dias.keys(), reverse=True)
    for idx, f_s in enumerate(fechas_desc):
        rr = 5 + idx
        d = dias[f_s]
        ws9.cell(rr, 1, datetime.combine(d["f_dt"], datetime.min.time())).number_format = "yyyy-mm-dd"
        ws9.cell(rr, 2, DIAS_SEMANA_ES.get(d["f_dt"].weekday(), ""))
        ws9.cell(rr, 3, d["tot"])
        ws9.cell(rr, 4, d["v"])
        ws9.cell(rr, 5, d["a"])
        ws9.cell(rr, 6, d["r"])
        ws9.cell(rr, 7, d["reb8"])
        ws9.cell(rr, 8, d["gan10"])
        ws9.cell(rr, 9, ", ".join(d["rojas"][:20]))
        top_ord = sorted(d["top"].items(), key=lambda kv: kv[1], reverse=True)[:5]
        ws9.cell(rr, 10, ", ".join(f"{m} ({p:+.1f}%)" for m, p in top_ord))

    for rr in range(5 + len(fechas_desc), ws9.max_row + 1):
        for cc in range(1, 11):
            ws9.cell(rr, cc).value = None


# ==============================================================================
# EXCEL MAESTRO V6 (DISEÑO 100% INTACTO + SINCRONIZACIÓN TOTAL)
# ==============================================================================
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

    radar_vivo = {}
    for idx_new, a in enumerate(reporte_ia.get("senales_activas_evaluadas") or []):
        tk = str(a.get("ticker") or "").strip().upper()
        if not tk or es_ticker_excluido_spot(tk):
            continue
        et_base, et_lbl, est_num = _etapa_con_estrellas(a.get("etapa_actual"))
        b_dec = round(float(a.get("blindaje_pct", 50)) / 100.0, 4)
        if est_num == 3:
            b_dec = max(0.89, b_dec)
        p_ini = float(a.get("precio_inicio") or 0.0)
        p_act = float(a.get("precio_actual") or p_ini)
        mkt = (mapa_mkt or {}).get(f"{tk}USDT")
        if mkt and float(mkt.get("precio_f") or 0.0) > 0:
            p_act = float(mkt["precio_f"])
        if p_ini <= 0:
            p_ini = p_act
        if p_ini >= MAX_PRECIO_SPOT:
            continue
        radar_vivo[tk] = {
            "ticker": tk, "etapa_base": et_base, "etapa_actual": et_lbl, "estrellas": est_num,
            "graduada_hoy": bool(a.get("graduada_hoy", False)),
            "blindaje_dec": b_dec,
            "precio_inicio": p_ini, "precio_actual": p_act,
            "estructura_1d": a.get("estructura_1d") or "Suelo / Base 1d",
            "fib_tag": a.get("fib_tag") or "Fib N/D",
            "stop_dec": round(LEYES_CONFIG["STOP_OPTIMO_PCT"] / 100.0, 4),
            "accion_matriz": a.get("accion_matriz") or et_base,
            "dictamen_ia": a.get("dictamen_ia") or "",
            "orden_previo": idx_new,
        }

    lista_final = sorted(
        radar_vivo.values(),
        key=lambda x: (
            0 if (x["estrellas"] == 3 and x["graduada_hoy"]) else (1 if x["estrellas"] == 3 else (2 if x["estrellas"] == 2 else 3)),
            -x["blindaje_dec"], x["orden_previo"],
        ),
    )
    pase_lista = reporte_ia.get("rojas_pase_preexplosion") or []
    ws2["A1"] = (
        f"ASISTENTE IA • ETAPA 1 CAZADOR TÁCTICO "
        f"({len(pase_lista)} PASAN HOY A PRE-EXPLOSIÓN ETAPA VERDE)"
    )
    ws2["A2"] = (
        f"Diagnóstico Global IA ({ahora_art().strftime('%d/%m/%Y %H:%M ART')}): "
        f"{len(lista_final)} monedas SPOT (<${MAX_PRECIO_SPOT:g}) activas • {len(pase_lista)} en pase limpio (ROJA hoy + AMARILLA impulso) | "
        f"Stop óptimo: {LEYES_CONFIG['STOP_OPTIMO_PCT']:.1f}%."
    )
    for idx, item in enumerate(lista_final, 5):
        est = item["estrellas"]
        zebra = FILL_ZEBRA if idx % 2 == 1 else FILL_NONE
        vals2 = [
            item["ticker"], item["etapa_actual"], item["blindaje_dec"], item["precio_inicio"],
            item["precio_actual"], f"=IF(D{idx}>0,(E{idx}-D{idx})/D{idx},0)",
            item["estructura_1d"], item["fib_tag"], item["stop_dec"],
            item["accion_matriz"], item["dictamen_ia"],
        ]
        for ci, v in enumerate(vals2, 1):
            c = ws2.cell(idx, ci, v)
            c.border = BORDER
            c.font = FONT_TICKER_ROJO if (ci == 1 and est == 3) else FONT_TICKER_BASE
            c.fill = zebra
            if ci == 2:
                c.fill, c.font = (FILL_ROJO, FONT_ROJO) if est == 3 else ((FILL_AMARILLO, FONT_AMARILLO) if est == 2 else (FILL_VERDE, FONT_VERDE))
            elif ci == 10 and "PRE-EXPLOSIÓN" in str(v):
                c.fill, c.font = FILL_PRE_EXP, FONT_PRE_EXP
            if ci in (3, 9):
                c.number_format = "0.0%"
            elif ci == 6:
                c.number_format = "+0.00%;-0.00%;0.00%"
            elif ci in (4, 5):
                c.number_format = "$#,##0.000000"
    for r_cl in range(5 + len(lista_final), max(ws2.max_row, 5 + len(lista_final) + 30) + 1):
        for c_cl in range(1, 12):
            cell_cl = ws2.cell(r_cl, c_cl)
            cell_cl.value = None
            cell_cl.fill = FILL_NONE
            cell_cl.border = Border()


def _cargar_mapa_ganadoras_top10(wb):
    registros = []
    max_fecha_gan = ""
    registros_ext = []
    candidatos_bot = sorted(glob.glob("AUDITORIA_VERDE_GANADORAS_UNIFICADA*.xlsx"))
    if candidatos_bot:
        wb_g = None
        try:
            wb_g = openpyxl.load_workbook(candidatos_bot[-1], read_only=True, data_only=True)
            if "VINETAS_HISTORIAL_GANADORAS" in wb_g.sheetnames:
                ws_vh = wb_g["VINETAS_HISTORIAL_GANADORAS"]
                for row in ws_vh.iter_rows(min_row=4, max_row=ws_vh.max_row, max_col=5, values_only=True):
                    f_s = str(row[1] or "").strip()[:10]
                    mon = str(row[2] or "").strip().upper()
                    sub = float(row[4]) if isinstance(row[4], (int, float)) else 0.0
                    if re.match(r"^\d{4}-\d{2}-\d{2}$", f_s) and mon and not es_ticker_excluido_spot(mon):
                        registros.append((f_s, mon, sub))
                        registros_ext.append((f_s, mon, sub))
                        if f_s > max_fecha_gan:
                            max_fecha_gan = f_s
        except Exception as e:
            print(f"⚠️ Aviso leyendo Ganadoras: {e}")
        finally:
            if wb_g is not None:
                wb_g.close()

    # Solo avanza max_fecha_gan desde fechas de registros reales (evita falso STRICT_OK por fecha_corte_art)
    dg, _ = cargar_json_auditado(HISTORIAL_GANADORAS_FILE)
    if isinstance(dg, dict):
        for k, v in dg.items():
            if re.match(r"^\d{4}-\d{2}-\d{2}$", str(k)) and isinstance(v, list) and v:
                if str(k) > max_fecha_gan:
                    max_fecha_gan = str(k)
                for it in v:
                    if not isinstance(it, dict):
                        continue
                    mon = str(it.get("nombre") or it.get("simbolo") or "").strip().upper()
                    if mon.endswith("USDT"):
                        mon = mon[:-4]
                    sub_pct = float(it.get("pct") or 0.0)
                    if mon and not es_ticker_excluido_spot(mon):
                        rec = (str(k), mon, sub_pct / 100.0)
                        registros.append(rec)
                        registros_ext.append(rec)
        for sym, info in (dg.get("registro_verdes") or {}).items():
            if not isinstance(info, dict):
                continue
            fv = str(info.get("fecha_verde") or "")[:10]
            mon = str(info.get("ticker") or (sym[:-4] if sym.endswith("USDT") else sym)).strip().upper()
            sub_pct = float(info.get("subida_real_pct") or 0.0)
            if re.match(r"^\d{4}-\d{2}-\d{2}$", fv) and mon and not es_ticker_excluido_spot(mon):
                if fv > max_fecha_gan:
                    max_fecha_gan = fv
                registros.append((fv, mon, sub_pct / 100.0))

    if "11_BITACORA_GANADORAS_VIVO" in wb.sheetnames:
        ws11 = wb["11_BITACORA_GANADORAS_VIVO"]
        existentes_11 = set()
        last_r11 = _ultima_fila_real(ws11, col_idx=3, start_row=14)
        for row in ws11.iter_rows(min_row=14, max_row=last_r11, min_col=2, max_col=7, values_only=True):
            f_val, mon_val, _, _, p_b, p_c = row
            if not mon_val:
                continue
            f_s = f_val.strftime("%Y-%m-%d") if hasattr(f_val, "strftime") else str(f_val or "")[:10]
            mon = str(mon_val).strip().upper()
            existentes_11.add((f_s, mon))
            if not registros_ext:
                sub = ((float(p_c) - float(p_b)) / float(p_b)) if (isinstance(p_b, (int, float)) and isinstance(p_c, (int, float)) and p_b > 0) else 0.0
                if re.match(r"^\d{4}-\d{2}-\d{2}$", f_s) and mon and not es_ticker_excluido_spot(mon):
                    registros.append((f_s, mon, sub))
                    if f_s > max_fecha_gan:
                        max_fecha_gan = f_s

        agregadas_11 = 0
        for f_s, mon, sub in sorted(set(registros_ext), key=lambda x: (x[0], x[1])):
            if (f_s, mon) in existentes_11:
                continue
            dt_f = _parsear_fecha_excel(f_s)
            if dt_f is None:
                continue
            last_r11 += 1
            ws11.cell(last_r11, 2, datetime.combine(dt_f, datetime.min.time())).number_format = "yyyy-mm-dd"
            ws11.cell(last_r11, 3, mon)
            ws11.cell(last_r11, 4, "SPOT_PURO")
            ws11.cell(last_r11, 7, sub)
            existentes_11.add((f_s, mon))
            agregadas_11 += 1
        if agregadas_11:
            print(f"✅ 11_BITACORA_GANADORAS_VIVO sincronizada (+{agregadas_11} filas nuevas).")

    hoy_iso = ahora_art().strftime("%Y-%m-%d")
    if max_fecha_gan and max_fecha_gan < hoy_iso:
        print(f"⚠️ Ganadoras desfasada: corte externo={max_fecha_gan} vs hoy={hoy_iso}.")
    elif not max_fecha_gan:
        print("⚠️ No se encontró archivo AUDITORIA_VERDE_GANADORAS_UNIFICADA*.xlsx ni registros en hoja 11.")

    por_fecha, win_t10, win_all = {}, {}, {}
    for f_s, mon, sub in registros:
        por_fecha.setdefault(f_s, []).append((sub, mon))
        win_all.setdefault(mon, []).append(f_s)
    for f_s, lista in por_fecha.items():
        for _, mon in sorted(lista, key=lambda x: x[0], reverse=True)[:10]:
            win_t10.setdefault(mon, []).append(f_s)
    return win_t10, win_all, max_fecha_gan


def _escribir_grilla_semanal(wb, sheet_name, titulo_banner, banner_color, items_dedup):
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(title=sheet_name)

    NAVY = "0F172A"
    DAY_HDR = "F1F5F9"
    SUB_HDR = "1E293B"
    RES_HDR = "7C5800"
    RES_SUB = "854D0E"
    TOP10_BG = "BBF7D0"
    GAN_BG = "DCFCE7"
    AMBER_BG = "FEF3C7"
    ZEBRA = "F8FAFC"

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    MESES_UP = {k: v.upper() for k, v in MESES_ES.items()}
    DIAS_UP = {k + 1: v.upper() for k, v in DIAS_SEMANA_ES.items()}

    fechas = sorted({it["fecha"] for it in items_dedup})
    ws.merge_cells("A1:AU1")
    rango_txt = f"{fechas[0]} a {fechas[-1]}" if fechas else "sin datos"
    ws["A1"] = f"{titulo_banner} ({rango_txt} • {len(items_dedup)} registros • LUNES A DOMINGO + RESUMEN SEMANAL)"
    ws["A1"].font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor=banner_color)
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    semanas = {}
    for it in items_dedup:
        d_obj = _parsear_fecha_excel(it["fecha"])
        if d_obj is None:
            continue
        iy, iw, iwd = d_obj.isocalendar()
        it["d_obj"] = d_obj
        semanas.setdefault((iy, iw), {}).setdefault(iwd, []).append(it)

    cur_row = 3
    for iy, iw in sorted(semanas.keys()):
        dias_sem = semanas[(iy, iw)]
        lunes_sem = date.fromisocalendar(iy, iw, 1)
        hdr_r, sub_r = cur_row, cur_row + 1
        max_len = 0

        resumen_map = {}
        for wd in range(1, 8):
            c0 = (wd - 1) * 6 + 1
            d_obj = lunes_sem + timedelta(days=wd - 1)
            sub = sorted(dias_sem.get(wd, []), key=lambda x: (-x["subida"], x["moneda"]))

            for item in sub:
                mon = item["moneda"]
                prev = resumen_map.get(mon)
                if prev is None or item["subida"] > prev["subida"]:
                    resumen_map[mon] = item

            ws.merge_cells(start_row=hdr_r, start_column=c0, end_row=hdr_r, end_column=c0 + 4)
            ct = ws.cell(hdr_r, c0, f"{d_obj.day} {MESES_UP.get(d_obj.month, '')} - {DIAS_UP.get(wd, '')}")
            ct.font = Font(name="Arial", size=9, bold=True, color=NAVY)
            ct.fill = PatternFill("solid", fgColor=DAY_HDR)
            ct.alignment = Alignment(horizontal="left", vertical="center")

            for k, lbl in enumerate(["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]):
                ch = ws.cell(sub_r, c0 + k, lbl)
                ch.font = Font(name="Arial", size=8, bold=True, color="FFFFFF")
                ch.fill = PatternFill("solid", fgColor=SUB_HDR)
                ch.alignment = Alignment(horizontal="center" if k != 1 else "left", vertical="center")
                ch.border = border

            for i_r, r in enumerate(sub):
                rr = sub_r + 1 + i_r
                p_actual = round(r["base"] * (1.0 + r["subida"]), 6)
                vals = [i_r + 1, r["moneda"], round(r["base"], 6), p_actual, r["subida"]]
                for k, v in enumerate(vals):
                    cell = ws.cell(rr, c0 + k, v)
                    cell.border = border
                    cell.font = Font(name="Arial", size=8, bold=(k == 1 and r["res"] in ("TOP 10", "GANADORA")))
                    if k in (1, 4) and r["res"] == "TOP 10":
                        cell.fill = PatternFill("solid", fgColor=TOP10_BG)
                    elif k in (1, 4) and r["res"] == "GANADORA":
                        cell.fill = PatternFill("solid", fgColor=GAN_BG)
                    elif k in (1, 4) and r["res"] == ">=+8%":
                        cell.fill = PatternFill("solid", fgColor=AMBER_BG)
                    elif i_r % 2 == 1:
                        cell.fill = PatternFill("solid", fgColor=ZEBRA)

                    if k == 0:
                        cell.alignment = Alignment(horizontal="center")
                    elif k == 1:
                        cell.alignment = Alignment(horizontal="left")
                    elif k in (2, 3):
                        cell.number_format = "0.000000"
                        cell.alignment = Alignment(horizontal="right")
                    elif k == 4:
                        cell.number_format = "0.00%"
                        cell.alignment = Alignment(horizontal="right")

            max_len = max(max_len, len(sub))

        c_res = 7 * 6 + 1
        top_sem = sorted(resumen_map.values(), key=lambda x: (-x["subida"], x["moneda"]))[:20]

        ws.merge_cells(start_row=hdr_r, start_column=c_res, end_row=hdr_r, end_column=c_res + 4)
        ct_r = ws.cell(hdr_r, c_res, "RESUMEN SEMANAL")
        ct_r.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")
        ct_r.fill = PatternFill("solid", fgColor=RES_HDR)
        ct_r.alignment = Alignment(horizontal="center", vertical="center")

        for k, lbl in enumerate(["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]):
            ch = ws.cell(sub_r, c_res + k, lbl)
            ch.font = Font(name="Arial", size=8, bold=True, color="FFFFFF")
            ch.fill = PatternFill("solid", fgColor=RES_SUB)
            ch.alignment = Alignment(horizontal="center" if k != 1 else "left", vertical="center")
            ch.border = border

        for i_r, r in enumerate(top_sem):
            rr = sub_r + 1 + i_r
            p_actual = round(r["base"] * (1.0 + r["subida"]), 6)
            vals = [i_r + 1, r["moneda"], round(r["base"], 6), p_actual, r["subida"]]
            for k, v in enumerate(vals):
                cell = ws.cell(rr, c_res + k, v)
                cell.border = border
                cell.font = Font(name="Arial", size=8, bold=(k in (1, 4)))
                if i_r % 2 == 1:
                    cell.fill = PatternFill("solid", fgColor=ZEBRA)
                if k == 0:
                    cell.alignment = Alignment(horizontal="center")
                elif k == 1:
                    cell.alignment = Alignment(horizontal="left")
                elif k in (2, 3):
                    cell.number_format = "0.000000"
                    cell.alignment = Alignment(horizontal="right")
                elif k == 4:
                    cell.number_format = "0.0%"
                    cell.alignment = Alignment(horizontal="right")

        max_len = max(max_len, len(top_sem))
        cur_row = sub_r + max_len + 3

    for slot_idx in range(8):
        c0 = slot_idx * 6 + 1
        ws.column_dimensions[get_column_letter(c0)].width = 4.5
        ws.column_dimensions[get_column_letter(c0 + 1)].width = 12
        ws.column_dimensions[get_column_letter(c0 + 2)].width = 10.5
        ws.column_dimensions[get_column_letter(c0 + 3)].width = 10.5
        ws.column_dimensions[get_column_letter(c0 + 4)].width = 9.5
        if slot_idx < 7:
            ws.column_dimensions[get_column_letter(c0 + 5)].width = 2.2

    ws.freeze_panes = "A3"


def actualizar_excel_tactico(hist_comp, grupos, reporte_ia, mapa_mkt=None, t0=0.0):
    if not os.path.exists(EXCEL_TACTICO_FILE):
        raise FileNotFoundError(f"❌ Falta {EXCEL_TACTICO_FILE}")

    wb = openpyxl.load_workbook(EXCEL_TACTICO_FILE)
    faltan = HOJAS_REQUERIDAS_V6 - set(wb.sheetnames)
    if faltan:
        wb.close()
        raise RuntimeError(f"❌ Hojas faltantes en V6: {sorted(faltan)}")

    ws2 = wb["2_RADAR_ACTIVO_IA"]
    ws3 = wb["3_REGISTRO_MAESTRO"]
    hoy_dt = datetime.combine(ahora_art().date(), datetime.min.time())
    hoy_iso = ahora_art().strftime("%Y-%m-%d")

    _actualizar_hoja_2_radar_activo(ws2, reporte_ia, mapa_mkt or {}, hoy_dt)

    last_r3 = _ultima_fila_real(ws3, col_idx=6, start_row=5)
    existentes = {}
    for r in range(5, last_r3 + 1):
        f_val = ws3.cell(r, 2).value
        f_s = f_val.strftime("%Y-%m-%d") if isinstance(f_val, datetime) else str(f_val or "")[:10]
        mon = str(ws3.cell(r, 6).value or "").strip().upper()
        cat = str(ws3.cell(r, 7).value or "").strip().upper()
        if f_s and mon:
            existentes[(f_s, mon, cat)] = r

    hora_now = ahora_art().strftime("%H:%M")
    regs_ord = sorted(
        hist_comp.values(),
        key=lambda r: (str(r.get("fecha_deteccion", "")), int(r.get("etapa_max", 1))),
    )
    for r in regs_ord:
        f_str = str(r.get("fecha_deteccion") or hoy_iso)[:10]
        f_dt = _parsear_fecha_excel_o_hoy(f_str)
        moneda = str(r.get("ticker") or r.get("symbol", "")[:-4]).upper()
        if not moneda or es_ticker_excluido_spot(moneda):
            continue
        et_max = int(r.get("etapa_max", 1))
        cat = "ROJA" if et_max == 3 else ("AMARILLA" if et_max == 2 else "VERDE")
        p_ini = float(r.get("precio_inicio") or 0.0)
        p_act = float(r.get("precio_actual") or p_ini)
        p_max = max(p_ini, p_act, float(r.get("precio_max") or 0.0))
        if p_ini <= 0 or p_ini >= MAX_PRECIO_SPOT:
            continue
        # Paridad 1:1 con _es_pase_preexplosion(): incluye ROJA y AMARILLA con impulso
        pasa_pre_exp = (cat == "ROJA") or bool(r.get("pasa_pre_exp", False))
        clave = (f_str, moneda, cat)
        if clave in existentes:
            row_idx = existentes[clave]
            ws3.cell(row_idx, 10).value = round(((p_act - p_ini) / p_ini), 4) if p_act > 0 else 0.0
            if p_max > float(ws3.cell(row_idx, 14).value or 0.0):
                ws3.cell(row_idx, 14).value = p_max
            ws3.cell(row_idx, 24).value = r.get("resultado_real", ws3.cell(row_idx, 24).value)
            if pasa_pre_exp:
                ws3.cell(row_idx, 25).value = "SÍ ➔ PRE-EXPLOSIÓN (ETAPA VERDE)"
                ws3.cell(row_idx, 34).value = "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)"
        else:
            last_r3 += 1
            per_s = f_dt.strftime("%Y-%m")
            ws3.cell(last_r3, 1, last_r3 - 4)
            ws3.cell(last_r3, 2, f_dt).number_format = "dd/mm/yyyy"
            ws3.cell(last_r3, 3, per_s)
            ws3.cell(last_r3, 4, f"{per_s} • {MESES_ES.get(f_dt.month, '')}")
            ws3.cell(last_r3, 5, hora_now)
            ws3.cell(last_r3, 6, moneda)
            ws3.cell(last_r3, 7, cat)
            ws3.cell(last_r3, 8, r.get("etiqueta_etapa", "1⭐ VERDE"))
            ws3.cell(last_r3, 9, p_ini)
            ws3.cell(last_r3, 10, round(((p_act - p_ini) / p_ini), 4) if p_act > 0 else 0.0)
            ws3.cell(last_r3, 14, p_max)
            ws3.cell(last_r3, 15, f"=IF(I{last_r3}>0,(N{last_r3}-I{last_r3})/I{last_r3},0)")
            ws3.cell(last_r3, 21, r.get("estructura_1d", "1d"))
            ws3.cell(last_r3, 22, r.get("fib_tag", "Fib N/D"))
            ws3.cell(last_r3, 23, float(r.get("rsi_1h") or 50.0))
            ws3.cell(last_r3, 24, r.get("resultado_real", "EN_MADURACION (<=3d)"))
            ws3.cell(last_r3, 25, "SÍ ➔ PRE-EXPLOSIÓN (ETAPA VERDE)" if pasa_pre_exp else "NO")
            if pasa_pre_exp:
                ws3.cell(last_r3, 34, "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)")
            ws3.cell(last_r3, 27, r.get("origen_dato", "Bot Cazador Táctico"))
            ws3.cell(last_r3, 35, "SÍ (65.5%)" if r.get("en_confluencia") else "NO")
            existentes[clave] = last_r3

    last_r3 = _sanear_y_deduplicar_maestro(ws3)
    _actualizar_textos_y_hoja_10(wb, ws3, last_r3)

    filas_hoy_maestro = 0
    for r in range(5, last_r3 + 1):
        fv = ws3.cell(r, 2).value
        fs = fv.strftime("%Y-%m-%d") if isinstance(fv, datetime) else str(fv or "")[:10]
        if fs == hoy_iso:
            filas_hoy_maestro += 1

    win_t10, win_all, max_fecha_gan = _cargar_mapa_ganadoras_top10(wb)
    buckets = {"12": {}, "13": {}, "14": {}}
    rojas_por_dia_mon = {}

    for r in range(5, last_r3 + 1):
        f_val = ws3.cell(r, 2).value
        f_s = f_val.strftime("%Y-%m-%d") if isinstance(f_val, datetime) else str(f_val or "")[:10]
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", f_s):
            continue
        mon = str(ws3.cell(r, 6).value or "").strip().upper()
        if not mon or es_ticker_excluido_spot(mon):
            continue
        cat = str(ws3.cell(r, 7).value or "").strip().upper()
        try:
            p_ini = float(ws3.cell(r, 9).value or 0.0)
            p_max = float(ws3.cell(r, 14).value or p_ini)
        except (TypeError, ValueError):
            continue
        if p_ini <= 0 or p_ini >= MAX_PRECIO_SPOT:
            continue
        sub_val = ((p_max - p_ini) / p_ini) if p_max >= p_ini else 0.0
        paso_txt = str(ws3.cell(r, 25).value or "").upper()
        if any(wd >= f_s for wd in win_t10.get(mon, [])):
            res = "TOP 10"
        elif any(wd >= f_s for wd in win_all.get(mon, [])):
            res = "GANADORA"
        elif round(sub_val * 100.0, 1) >= 8.0:
            res = ">=+8%"
        else:
            res = "NO"

        if cat == "AMARILLA":
            prev = buckets["13"].get((f_s, mon))
            if prev is None or sub_val > prev["subida"]:
                buckets["13"][(f_s, mon)] = {
                    "fecha": f_s, "moneda": mon, "base": p_ini, "subida": sub_val, "res": res
                }

        es_roja = cat == "ROJA"
        es_pase = ("SÍ" in paso_txt or "SI" in paso_txt)
        if es_roja or es_pase:
            k = (mon, f_s)
            prev_r = rojas_por_dia_mon.get(k)
            if prev_r is None or sub_val > prev_r["subida"]:
                rojas_por_dia_mon[k] = {
                    "moneda": mon,
                    "fecha": f_s,
                    "es_roja": es_roja or (prev_r["es_roja"] if prev_r else False),
                    "es_pase": es_pase or (prev_r["es_pase"] if prev_r else False),
                    "base": p_ini,
                    "subida": sub_val,
                    "res": res,
                }

    rojas_ordenadas = sorted(
        rojas_por_dia_mon.values(),
        key=lambda x: (x["fecha"], -x["subida"], x["moneda"]),
    )
    ult_roja_por_mon = {}
    conteo_dia_12, conteo_dia_14 = Counter(), Counter()
    for row_r in rojas_ordenadas:
        mon = row_r["moneda"]
        f_s = row_r["fecha"]
        d_cur = _parsear_fecha_excel(f_s)
        prev_d = ult_roja_por_mon.get(mon)
        if COOLDOWN_HOJAS_DIAS > 0 and d_cur is not None and prev_d is not None and (d_cur - prev_d).days <= COOLDOWN_HOJAS_DIAS:
            continue
        if d_cur is not None:
            ult_roja_por_mon[mon] = d_cur

        item_b = {
            "fecha": f_s,
            "moneda": mon,
            "base": row_r["base"],
            "subida": row_r["subida"],
            "res": row_r["res"],
        }
        if row_r["es_pase"] and conteo_dia_12[f_s] < TOP_PASE_DIA:
            buckets["12"][(f_s, mon)] = item_b
            conteo_dia_12[f_s] += 1
        if row_r["es_roja"] and conteo_dia_14[f_s] < TOP_PASE_DIA:
            buckets["14"][(f_s, mon)] = item_b
            conteo_dia_14[f_s] += 1

    _escribir_grilla_semanal(wb, "12_PASE_PREEXPLOSION_DIA", "CAZADOR TÁCTICO • PASE DIARIO A PRE-EXPLOSIÓN", "1E293B", list(buckets["12"].values()))
    _escribir_grilla_semanal(wb, "13_AMARILLAS_POR_DIA", "CAZADOR TÁCTICO • AMARILLAS POR DÍA", "B45309", list(buckets["13"].values()))
    _escribir_grilla_semanal(wb, "14_ROJAS_POR_DIA", "CAZADOR TÁCTICO • ROJAS POR DÍA", "991B1B", list(buckets["14"].values()))

    _actualizar_rangos_formulas_maestro(wb, last_r3)
    _actualizar_hoja_4_ranking_monedas(wb, ws3, last_r3)
    _actualizar_hoja_7_graduadas(wb, ws3, last_r3)
    _actualizar_hoja_8_escapadas(wb, ws3, last_r3)
    _actualizar_hoja_9_registro_diario(wb, ws3, last_r3)

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    tmp_xls = f"{EXCEL_TACTICO_FILE}.{os.getpid()}.tmp.xlsx"
    wb.save(tmp_xls)
    wb.close()
    del wb
    gc.collect()
    os.replace(tmp_xls, EXCEL_TACTICO_FILE)
    return max_fecha_gan, filas_hoy_maestro


def _evaluar_cadena_ganadoras(estado_ganadoras: str, max_fecha_gan: str, hoy_iso: str):
    dt_max = _parsear_fecha_excel(max_fecha_gan)
    dt_hoy = _parsear_fecha_excel(hoy_iso)
    if dt_max is None or dt_hoy is None:
        return "DESFASADO_GANADORAS", 999
    dias_diff = max(0, (dt_hoy - dt_max).days)
    ok = (estado_ganadoras in ("OK", "STALE")) and (dias_diff <= MAX_DIAS_DESFASE_GANADORAS)
    return ("STRICT_OK" if ok else "DESFASADO_GANADORAS"), dias_diff


def construir_reporte_ia_tactico(hist_comp, grupos, btc_ref, estado_ganadoras, sha_excel, max_fecha_gan):
    ahora = ahora_art()
    hoy_iso = ahora.strftime("%Y-%m-%d")
    corte_art = ahora.strftime("%Y-%m-%d %H:%M:%S ART")
    regs = list(hist_comp.values())
    total = len(regs)
    exitosos = [r for r in regs if float(r.get("max_gain_pct") or 0.0) >= 6.0]
    tasa_exito = round((len(exitosos) / total) * 100, 1) if total > 0 else 0.0
    estado_cadena, dias_diff = _evaluar_cadena_ganadoras(estado_ganadoras, max_fecha_gan, hoy_iso)

    activas = []
    for grp in ("ROJO", "AMARILLO", "VERDE"):
        for it in grupos.get(grp, []):
            _, etapa_lbl, est_num = _etapa_con_estrellas(grp)
            if est_num == 3 and it.get("es_roja_comprimida"):
                etapa_lbl = "ROJA COMPRIMIDA (3⭐⭐⭐)"
            blindaje = max(94, int(it.get("probabilidad_pct", 94))) if est_num == 3 else int(it.get("probabilidad_pct", 50))
            rec = {
                "symbol": it.get("symbol", f"{it.get('base', '')}USDT"),
                "ticker": it.get("base", ""),
                "etapa_base": grp,
                "etapa_actual": etapa_lbl,
                "estrellas": est_num,
                "graduada_hoy": bool(it.get("graduada_hoy", False)),
                "es_roja_comprimida": bool(it.get("es_roja_comprimida", False)),
                "blindaje_pct": blindaje,
                "precio_inicio": float(it.get("precio_inicio") or 0.0),
                "precio_actual": float(it.get("precio_f") or 0.0),
                "var_seq_pct": float(it.get("var_seq") or 0.0),
                "vol_surge": float(it.get("vol_surge") or 1.0),
                "estructura_1d": it.get("estructura_1d", "Suelo / Base 1d"),
                "fib_tag": it.get("fib_tag", "Fib N/D"),
                "stop_sugerido_pct": LEYES_CONFIG["STOP_OPTIMO_PCT"],
                "dictamen_ia": it.get("motivo_ia", ""),
            }
            rec["accion_matriz"] = (
                "✅ PASA A PRE-EXPLOSIÓN (ETAPA VERDE)"
                if _es_pase_preexplosion(rec)
                else grp
            )
            activas.append(rec)

    rojas_pase = [a for a in activas if _es_pase_preexplosion(a)]

    return {
        "id_ciclo": f"CT-{ahora.strftime('%Y%m%d-%H%M%S')}",
        "schema_version": SCHEMA_VERSION_CONTRATO,
        "estado_json": "OK",
        "estado_cadena": estado_cadena,
        "dias_desfase_ganadoras": dias_diff,
        "ts_epoch": int(ahora.timestamp()),
        "ttl_minutos": TTL_REPORTE_MINUTOS,
        "fecha_actualizacion": corte_art,
        "corte_vivo_art": corte_art,
        "btc_ref_usdt": btc_ref,
        "estado_ganadoras_json": estado_ganadoras,
        "max_fecha_ganadoras": max_fecha_gan,
        "sha256_excel_v6": sha_excel,
        "spot_puro_only": True,
        "max_precio_spot": MAX_PRECIO_SPOT,
        "excluidos_sinteticos_count": len(EXCLUDED_SYNTHETIC_B),
        "ventana_memoria_dias": VENTANA_MEMORIA_DIAS,
        "top_pase_dia": TOP_PASE_DIA,
        "cooldown_hojas_dias": COOLDOWN_HOJAS_DIAS,
        "excel_maestro": EXCEL_TACTICO_FILE,
        "total_senales_historicas": total,
        "tasa_exito_6pct": tasa_exito,
        "stop_optimo_sugerido_pct": LEYES_CONFIG["STOP_OPTIMO_PCT"],
        "rojas_pase_preexplosion": rojas_pase,
        "senales_activas_evaluadas": activas,
    }


def _tg_post(endpoint, data=None, files=None):
    if not TELEGRAM_BOT_TOKEN:
        return False
    topic_num = int(TELEGRAM_TOPIC_ID) if str(TELEGRAM_TOPIC_ID).isdigit() else 0
    if topic_num <= 1:
        return False
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/{endpoint}"
    payload = dict(data or {})
    payload["chat_id"] = TELEGRAM_CHAT_ID
    payload["message_thread_id"] = topic_num
    try:
        r = requests.post(url, data=payload, files=files, timeout=20)
        return r.status_code == 200 and bool(r.json().get("ok"))
    except Exception:
        return False


def enviar_reporte_telegram_tactico(grupos, dictamen, alertas, reporte_ia, historial):
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    n_pase = len(reporte_ia.get("rojas_pase_preexplosion") or [])
    cabecera = (
        f"🔥 <b>CAZADOR TÁCTICO • {SCHEMA_VERSION_CONTRATO}</b>\n"
        f"🗓 <code>{ts_art}</code> | BTC: <b>{formatear_precio(reporte_ia.get('btc_ref_usdt'))}</b> | "
        f"Cadena: <code>{reporte_ia.get('estado_cadena')}</code>\n"
        f"📊 🔴 <b>{len(grupos['ROJO'])}</b> | 🟡 <b>{len(grupos['AMARILLO'])}</b> | 🟢 <b>{len(grupos['VERDE'])}</b> | "
        f"🚀 Pase hoy: <b>{n_pase}</b>\n"
        f"🧠 <i>{html.escape(dictamen)}</i>"
    )
    _tg_post("sendMessage", {"text": cabecera, "parse_mode": "HTML", "disable_web_page_preview": True})
    if os.path.exists(EXCEL_TACTICO_FILE):
        sha_actual = _hash_archivo_sha256(EXCEL_TACTICO_FILE)
        if historial.get("ultimo_excel_sha256") != sha_actual:
            with open(EXCEL_TACTICO_FILE, "rb") as f_xls:
                if _tg_post(
                    "sendDocument",
                    {"caption": f"📊 Maestro V6 ({ahora_art().strftime('%Y-%m-%d')})", "parse_mode": "HTML"},
                    files={"document": f_xls},
                ):
                    historial["ultimo_excel_sha256"] = sha_actual
                    historial["ultimo_envio_excel"] = ahora_art().strftime("%Y-%m-%d %H:%M")
                    guardar_historial(historial)


def main():
    t0 = time.time()
    with file_lock():
        activos, tickers = obtener_datos_binance()
        if not activos or not tickers:
            print("❌ Sin datos válidos de Binance.")
            sys.exit(1)

        rep_excel, mapa_v6_conf = cargar_contexto_excel_v6()
        mapa_pre, estado_ganadoras = cargar_mapa_pre_explosion(mapa_v6_conf)
        historial = cargar_historial()
        grupos, historial, dictamen, alertas, mapa_mkt, btc_ref = ejecutar_posta_colores(
            tickers, activos, historial, mapa_pre, rep_excel, t0=t0
        )
        hist_comp = actualizar_historial_completo_tactico(historial, mapa_mkt, mapa_pre, grupos)

        reporte_ia = construir_reporte_ia_tactico(hist_comp, grupos, btc_ref, estado_ganadoras, "", "")
        max_fecha_gan, filas_hoy_maestro = actualizar_excel_tactico(hist_comp, grupos, reporte_ia, mapa_mkt, t0=t0)

        ahora = ahora_art()
        hoy_iso = ahora.strftime("%Y-%m-%d")
        estado_cadena, dias_diff = _evaluar_cadena_ganadoras(estado_ganadoras, max_fecha_gan, hoy_iso)
        reporte_ia["max_fecha_ganadoras"] = max_fecha_gan
        reporte_ia["dias_desfase_ganadoras"] = dias_diff
        reporte_ia["estado_cadena"] = estado_cadena
        reporte_ia["sha256_excel_v6"] = _hash_archivo_sha256(EXCEL_TACTICO_FILE)
        _guardar_json_atomico(REPORTE_IA_TACTICO_FILE, reporte_ia)

        if filas_hoy_maestro == 0 and ahora.hour >= 12:
            _tg_post(
                "sendMessage",
                {
                    "text": (
                        f"⚠️ <b>ALERTA GAP SAFEGUARD</b>\n"
                        f"<code>3_REGISTRO_MAESTRO</code> tiene <b>0 filas</b> para <code>{hoy_iso}</code> "
                        f"a las <code>{ahora.strftime('%H:%M ART')}</code>. Revisar workflow de GitHub Actions."
                    ),
                    "parse_mode": "HTML",
                },
            )

        if REQUIRE_SYNC_GANADORAS and reporte_ia["estado_cadena"] != "STRICT_OK":
            print(
                f"❌ Abortado por REQUIRE_SYNC_GANADORAS: {reporte_ia['estado_cadena']} "
                f"(max_fecha_gan={max_fecha_gan}, hoy={hoy_iso}, diff={dias_diff}d)"
            )
            sys.exit(2)

        enviar_reporte_telegram_tactico(grupos, dictamen, alertas, reporte_ia, historial)
        print(
            f"✅ Unificado OK en {time.time() - t0:.1f}s | BTC={btc_ref} | "
            f"filas_hoy={filas_hoy_maestro} | pase={len(reporte_ia['rojas_pase_preexplosion'])} | "
            f"cadena={reporte_ia['estado_cadena']} | max_gan={max_fecha_gan} (diff={dias_diff}d)"
        )


if __name__ == "__main__":
    main()
