import os
import re
import json
import math
import time
import shutil
import calendar
import tempfile
import statistics
from datetime import datetime, timedelta, timezone
import requests
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ==============================================================================
# CONFIGURACIÓN PRINCIPAL (UNIFICADO SOBRE v10_RESUMEN_EJECUTIVO)
# ==============================================================================
EXCEL_UNIFICADO_FILE = "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA_CON_ESPEJO_v10_RESUMEN_EJECUTIVO.xlsx"
EXCEL_UNIFICADO_LEGACY_SPACE = "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx"
EXCEL_UNIFICADO_LEGACY_SPACE_2 = "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA .xlsx"
EXCEL_ESPEJO_PREEXP_FILE = "AUDITORIA_VERDE_GANADORAS_UNIFICADA.xlsx"
EXCEL_HISTORICO_BACKUP_FILE = "EXCEL_HISTORICO_BACKUP.xlsx"
EXCEL_AUDITORIA_FILE = EXCEL_UNIFICADO_FILE

HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
RADAR_HISTORIAL_FILE = "radar_pre_explosion_historial.json"
RADAR_BACKUP_FILE = "radar_pre_explosion_backup.json"
ESTADO_PRE_EXP_FILE = "estado_alertas_cripto.json"
AUTOPSIA_CACHE_FILE = "autopsia_ganadoras_cache.json"
PREGATILLO_LOG_FILE = "pre_gatillo_historial_log.json"
DASHBOARD_GANADORAS_IMG = "dashboard_monedas_ganadoras.png"

BACKUP_DIR = "backups_ganadoras"
MAX_BACKUPS_POR_ARCHIVO = 7

DASHBOARD_BASE_URL = os.getenv(
    "DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/"
).strip().rstrip("/")

HOJAS_UNIFICADAS = [
    "RESUMEN_EJECUTIVO",
    "NOVIEMBRE 2026",
    "DICIEMBRE 2026",
    "DICIEMBRE 2026_ESPEJO",
    "COMPARATIVA_MENSUAL",
    "ASISTENTE_IA_GANADORAS",
    "PARAMETROS_RADAR",
    "DETALLE_OPERACIONES",
    "CRUCE_Y_PATRONES",
    "AUTOPSIA_VIVA_GANADORAS",
    "VINETAS_HISTORIAL_GANADORAS",
    "VINETAS_PERFIL_MONEDA",
    "PRE_GATILLO_LOG",
    "AUTOPSIA_FORENSE_ESPEJO",
]

# Parámetros calibrados sobre AUTOPSIA_VIVA_GANADORAS
PREGATILLO_BB_1H_MAX = 10.0
PREGATILLO_TAKER_MIN = 50.0
PREGATILLO_VOL_5M_MIN = 1.5
PREGATILLO_RSI_1H_MIN = 50.0
PREGATILLO_RSI_1H_MAX = 72.0

EXCLUDED_SYNTHETIC_B = {
    "WBTC", "WBETH", "BETH", "WETH", "FDUSD", "TUSD", "USDC", "USDP", "BUSD",
    "DAI", "USDE", "EUR", "AEUR", "EURI", "USD1", "RLUSD", "XUSD", "USTC",
    "PAXG", "SOXLB", "SOXSB", "AXTIB", "BABAB", "BMNRB", "BNCB", "BOTB",
    "BRKBB", "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB", "CRWVB",
    "CYPHB", "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB", "GLWB",
    "HOODB", "HPEB", "IBMB", "INTCB", "INTWB", "IRENB", "KORUB", "LITEB",
    "LLYB", "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB", "MUUB", "MVLLB",
    "NBISB", "NVDAB", "POPMARTB", "SKDDB", "SKHYB", "SNDKB", "SNXXB", "AVGOB",
    "BEB", "QQQB", "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB", "AMZNB",
    "GOOGLB", "METAB", "MSFTB", "SQQQB", "TQQQB",
    "ZHIPUB", "SHAZB", "ASTSB", "SECZB", "UVXYB", "SKUUB", "USDEB", "STXB", "AGPUB",
    "CLV", "CREAM", "ELF", "ERN", "FLM", "HIFI", "HOOK", "KDA", "REN",
}
_DEFAULT_HIGH_CAP = {
    "BTC", "ETH", "BNB", "SOL", "QNT", "COMP", "XRP", "ADA", "DOGE", "TRX",
}
_ENV_HIGH_CAP = {
    s.strip().upper()
    for s in os.getenv("EXCLUDED_HIGH_CAP", "").split(",")
    if s.strip()
}
EXCLUDED_HIGH_CAP = _DEFAULT_HIGH_CAP | _ENV_HIGH_CAP

LEVERAGED_SUFFIXES = ("UP", "DOWN", "BULL", "BEAR", "3L", "3S", "5L", "5S")
SPOT_WHITELIST_CONTAINS_UP = {"JUP", "SUPER", "SYRUP", "PUP"}
SPOT_WHITELIST_B_SUFFIX = {"BNB", "BOB", "YB", "USARB"}

ZONA_ART = timezone(timedelta(hours=-3))
UMBRAL_GANADORA_PCT = 5.0
UMBRAL_RECLASIFICACION_TARDIA_PCT = 8.0
VENTANA_MADURACION_RADAR_DIAS = 10
VENTANA_COMPRIMIDA_RECIENTE_DIAS = 14
MEMORIA_HISTORICA_DIAS = 45

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "").strip()
TOPIC_ID_GANADORAS = os.getenv("TOPIC_ID_GANADORAS", "").strip()
TOPIC_ID_CENTRAL = os.getenv("TOPIC_ID_CENTRAL", "").strip()
ENVIAR_EXCEL_SIEMPRE = os.getenv("ENVIAR_EXCEL_SIEMPRE", "1").strip()
FORZAR_SEMANAL = os.getenv("FORZAR_SEMANAL", "0").strip()

MESES_ES = {
    1: "ENERO", 2: "FEBRERO", 3: "MARZO", 4: "ABRIL",
    5: "MAYO", 6: "JUNIO", 7: "JULIO", 8: "AGOSTO",
    9: "SEPTIEMBRE", 10: "OCTUBRE", 11: "NOVIEMBRE", 12: "DICIEMBRE",
}

DIAS_SEMANA_ES = {
    0: "LUNES", 1: "MARTES", 2: "MIERCOLES", 3: "JUEVES",
    4: "VIERNES", 5: "SABADO", 6: "DOMINGO",
}


def ahora_art() -> datetime:
    return datetime.now(ZONA_ART)


def crear_backup_archivo(ruta: str, max_backups: int = MAX_BACKUPS_POR_ARCHIVO) -> str:
    if not ruta or not os.path.exists(ruta):
        return ""
    try:
        os.makedirs(BACKUP_DIR, exist_ok=True)
        base = os.path.basename(ruta)
        stem, ext = os.path.splitext(base)
        ts = ahora_art().strftime("%Y%m%d_%H%M%S")
        destino = os.path.join(BACKUP_DIR, f"{stem}__{ts}{ext}")
        shutil.copy2(ruta, destino)

        prefijo = f"{stem}__"
        encontrados = sorted(
            [
                os.path.join(BACKUP_DIR, fn)
                for fn in os.listdir(BACKUP_DIR)
                if fn.startswith(prefijo) and fn.endswith(ext)
            ],
            key=os.path.getmtime,
            reverse=True,
        )
        for viejo in encontrados[max_backups:]:
            try:
                os.remove(viejo)
            except Exception:
                pass
        return destino
    except Exception as e:
        print(f"[WARN] No se pudo crear backup de {ruta}: {e}")
        return ""


def cargar_json(ruta: str, default):
    if not os.path.exists(ruta):
        return default
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:
        print(f"[WARN] No se pudo leer {ruta}: {e}")
        return default


def guardar_json(ruta: str, data, hacer_backup: bool = False):
    dir_name = os.path.dirname(os.path.abspath(ruta)) or "."
    os.makedirs(dir_name, exist_ok=True)
    if hacer_backup and os.path.exists(ruta):
        crear_backup_archivo(ruta)
    raw = json.dumps(data, ensure_ascii=False, indent=2)
    fd, tmp_name = tempfile.mkstemp(prefix=".tmp_", suffix=".json", dir=dir_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(raw)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_name, ruta)
    except Exception:
        if os.path.exists(tmp_name):
            os.remove(tmp_name)
        raise


def normalizar_simbolo(raw: str) -> str:
    s = str(raw or "").strip().upper()
    if s.endswith("FDUSD"):
        s = s[:-5]
    elif s.endswith("USDT") or s.endswith("BUSD"):
        s = s[:-4]
    return s.strip()


def es_ticker_basura(simbolo: str) -> bool:
    s = str(simbolo or "").strip()
    if not s or not s.isascii():
        return True
    if re.match(r"^[\d\.]+$", s):
        return True
    return False


def clasificar_categoria_escape(simbolo: str) -> str:
    s = normalizar_simbolo(simbolo)
    if es_ticker_basura(s):
        return "Basura Ticker"
    if s in EXCLUDED_HIGH_CAP:
        return "Major EXCL_RADAR"
    if s in EXCLUDED_SYNTHETIC_B or (s.endswith("B") and len(s) >= 4 and s not in SPOT_WHITELIST_B_SUFFIX):
        return "Sintético *B"
    return "Altcoin Real — Filtro/Cupo"


def es_spot_puro(simbolo: str) -> bool:
    s = normalizar_simbolo(simbolo)
    if not s or es_ticker_basura(s):
        return False
    if not re.match(r"^[A-Z0-9]+$", s):
        return False
    if s in EXCLUDED_SYNTHETIC_B or s in EXCLUDED_HIGH_CAP:
        return False
    if s.endswith("B") and len(s) >= 4 and s not in SPOT_WHITELIST_B_SUFFIX:
        return False
    if s not in SPOT_WHITELIST_CONTAINS_UP and any(s.endswith(suf) for suf in LEVERAGED_SUFFIXES):
        return False
    return True


def calcular_recorrido_desde_ruta(ruta_colores: str) -> str:
    rc = str(ruta_colores or "").strip()
    tiene_amarilla = ("🟡" in rc) or ("AMARILLA" in rc.upper()) or ("A" in rc.upper().split("->"))
    return "V->A->R" if tiene_amarilla else "V->R"


def evaluar_estado_pre_gatillo(
    bb_1h_pct: float,
    taker_buy_pct: float,
    vol_5m_max: float,
    rsi_1h: float,
    macd_positivo: bool = False,
) -> tuple:
    bb_ok = (bb_1h_pct is not None) and (bb_1h_pct <= PREGATILLO_BB_1H_MAX)
    taker_ok = (taker_buy_pct is not None) and (taker_buy_pct >= PREGATILLO_TAKER_MIN)
    vol_ok = (vol_5m_max is not None) and (vol_5m_max >= PREGATILLO_VOL_5M_MIN)
    rsi_ok = (rsi_1h is not None) and (PREGATILLO_RSI_1H_MIN <= rsi_1h <= PREGATILLO_RSI_1H_MAX)

    score = 0
    if bb_ok:
        score += 3
    if taker_ok:
        score += 3
    if macd_positivo:
        score += 2
    if vol_ok:
        score += 3
    if rsi_ok:
        score += 2

    armada = bb_ok and taker_ok and (macd_positivo or (rsi_1h is not None and rsi_1h >= PREGATILLO_RSI_1H_MIN))
    if armada and vol_ok and rsi_ok:
        return "GATILLO_CONFIRMADO", score
    if armada:
        return "ARMADA_VIGILANCIA", score
    return "EN_ESPERA_CAJA", score


def fmt_precio(val) -> str:
    try:
        x = float(val)
    except Exception:
        return str(val)
    if x == 0:
        return "0"
    if abs(x) >= 1:
        return f"{x:.5f}".rstrip("0").rstrip(".")
    return f"{x:.8f}".rstrip("0").rstrip(".")


def fmt_vol(val) -> str:
    try:
        v = float(val or 0)
    except Exception:
        return "$0.0M"
    if v >= 1_000_000:
        return f"${v / 1_000_000:.1f}M"
    if v >= 1_000:
        return f"${v / 1_000:.0f}K"
    return f"${v:.0f}"


def guardar_historial_ganadoras_sincronizado(dias_combinados: dict, hacer_backup: bool = True):
    now = ahora_art()
    registro_verdes = {}
    for f_str in sorted(dias_combinados.keys()):
        for it in dias_combinados.get(f_str, []):
            if not isinstance(it, dict):
                continue
            tk = normalizar_simbolo(it.get("nombre") or it.get("simbolo") or "")
            if not tk or not es_spot_puro(tk):
                continue
            sym = f"{tk}USDT"
            pct_v = float(it.get("pct", 0) or 0)
            prev = registro_verdes.get(sym)
            if prev is None or f_str >= prev.get("fecha_verde", ""):
                registro_verdes[sym] = {
                    "ticker": tk,
                    "fecha_verde": f_str,
                    "subida_real_pct": round(pct_v, 2),
                }

    payload = dict(dias_combinados)
    payload["id_ciclo"] = f"GAN-{now.strftime('%Y%m%d-%H%M')}"
    payload["registro_verdes"] = registro_verdes
    payload["fecha_corte_art"] = now.strftime("%Y-%m-%d")
    payload["ts_epoch"] = int(now.timestamp())
    payload["corte_vivo_art"] = now.strftime("%Y-%m-%d %H:%M:%S ART")
    guardar_json(HISTORIAL_GANADORAS_FILE, payload, hacer_backup=hacer_backup)


def extraer_dias_desde_historial_ganadoras(raw_data) -> dict:
    if not isinstance(raw_data, dict):
        return {}
    meta_keys = {"id_ciclo", "registro_verdes", "fecha_corte_art", "ts_epoch", "corte_vivo_art"}
    out = {}
    for k, v in raw_data.items():
        if k in meta_keys or not re.match(r"^\d{4}-\d{2}-\d{2}$", str(k)):
            continue
        if isinstance(v, list) and v:
            out[str(k)] = v
    return out


def filtrar_congeladas(limpios: list, dias_combinados: dict, fecha_hoy_str: str) -> list:
    fechas_previas = sorted([f for f in dias_combinados.keys() if f < fecha_hoy_str], reverse=True)[:3]
    if len(fechas_previas) < 2:
        return limpios

    vistos_identicos = {}
    for fp in fechas_previas:
        for it in dias_combinados.get(fp, []):
            nom = normalizar_simbolo(it.get("nombre", ""))
            key = (nom, round(float(it.get("base", 0) or 0), 6), round(float(it.get("actual", 0) or 0), 6))
            vistos_identicos[key] = vistos_identicos.get(key, 0) + 1

    filtrados = []
    for it in limpios:
        key = (it["nombre"], round(it["base"], 6), round(it["actual"], 6))
        if vistos_identicos.get(key, 0) >= 2:
            print(f"[GUARD] Ticker congelado omitido hoy: {it['nombre']} ({it['base']} -> {it['actual']})")
            continue
        filtrados.append(it)
    return filtrados


def purgar_congeladas_historico(dias_combinados: dict, min_reps: int = 3) -> tuple:
    apariciones = {}
    for f_str, lista in dias_combinados.items():
        if not isinstance(lista, list):
            continue
        for it in lista:
            if not isinstance(it, dict):
                continue
            nom = normalizar_simbolo(it.get("nombre") or it.get("simbolo") or "")
            if not nom:
                continue
            try:
                b = round(float(it.get("base", 0) or 0), 6)
                a = round(float(it.get("actual", 0) or 0), 6)
            except Exception:
                continue
            apariciones.setdefault((nom, b, a), set()).add(f_str)

    congeladas = {k for k, fechas in apariciones.items() if len(fechas) >= min_reps}
    if not congeladas:
        return dias_combinados, 0

    eliminadas = 0
    dias_limpios = {}
    for f_str, lista in dias_combinados.items():
        nueva_lista = []
        for it in lista:
            nom = normalizar_simbolo(it.get("nombre") or it.get("simbolo") or "")
            try:
                b = round(float(it.get("base", 0) or 0), 6)
                a = round(float(it.get("actual", 0) or 0), 6)
            except Exception:
                nueva_lista.append(it)
                continue
            if (nom, b, a) in congeladas:
                eliminadas += 1
                continue
            nueva_lista.append(it)
        if nueva_lista:
            dias_limpios[f_str] = nueva_lista

    tickers_purgados = sorted({k[0] for k in congeladas})
    print(f"[GUARD] Purga histórica automática: -{eliminadas} filas congeladas ({tickers_purgados})")
    return dias_limpios, eliminadas


def obtener_tickers_binance() -> dict:
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Accept": "application/json",
    }
    endpoints_binance = [
        "https://data-api.binance.vision/api/v3/ticker/24hr",
        "https://api-gcp.binance.com/api/v3/ticker/24hr",
        "https://api1.binance.com/api/v3/ticker/24hr",
        "https://api2.binance.com/api/v3/ticker/24hr",
        "https://api3.binance.com/api/v3/ticker/24hr",
        "https://api.binance.com/api/v3/ticker/24hr",
    ]
    errores = []
    for url in endpoints_binance:
        try:
            r = requests.get(url, headers=headers, timeout=20)
            r.raise_for_status()
            data = r.json()
            resultado = {}
            for item in data:
                sym = item.get("symbol", "")
                if not sym.endswith("USDT"):
                    continue
                base = sym[:-4]
                if not es_spot_puro(base):
                    continue
                try:
                    precio = float(item.get("lastPrice", 0) or 0)
                    pct = float(item.get("priceChangePercent", 0) or 0)
                    vol = float(item.get("quoteVolume", 0) or 0)
                except Exception:
                    continue
                if precio > 0:
                    resultado[base] = {
                        "simbolo": base,
                        "par": sym,
                        "precio": precio,
                        "pct_24h": pct,
                        "volumen_usdt": vol,
                    }
            if resultado:
                print(f"[INFO] Tickers obtenidos desde: {url} ({len(resultado)} pares)")
                return resultado
        except Exception as e:
            errores.append(f"{url} -> {e}")

    raise RuntimeError("Sin acceso a endpoints de mercado: " + " | ".join(errores))


def leer_detalle_operaciones_desde_wb(wb: openpyxl.Workbook) -> list:
    if "DETALLE_OPERACIONES" not in wb.sheetnames:
        return []
    ws = wb["DETALLE_OPERACIONES"]
    registros = []
    for rr in range(2, ws.max_row + 1):
        mon = normalizar_simbolo(ws.cell(rr, 1).value)
        if not mon or not es_spot_puro(mon):
            continue
        f_rad = str(ws.cell(rr, 4).value or "").strip()[:10]
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", f_rad):
            continue
        try:
            p_rad = float(ws.cell(rr, 5).value or 0)
        except Exception:
            p_rad = 0.0
        cat = str(ws.cell(rr, 3).value or "🏆 TOP ORO").strip()
        est = str(ws.cell(rr, 6).value or "HISTORIAL").strip()
        registros.append({
            "moneda": mon,
            "fecha_radar": f_rad,
            "precio_radar": p_rad,
            "categoria": cat,
            "estado": est,
        })
    return registros


def fusionar_y_deduplicar_radar(listas_radar: list) -> list:
    mapa = {}
    for lista in listas_radar:
        if not isinstance(lista, list):
            continue
        for x in lista:
            if not isinstance(x, dict):
                continue
            mon = normalizar_simbolo(x.get("moneda") or x.get("simbolo") or "")
            f_rad = str(x.get("fecha_radar") or x.get("fecha") or "").strip()[:10]
            if not mon or not es_spot_puro(mon) or not re.match(r"^\d{4}-\d{2}-\d{2}$", f_rad):
                continue
            try:
                p_rad = float(x.get("precio_radar") or x.get("precio") or 0)
            except Exception:
                p_rad = 0.0
            cat = str(x.get("categoria") or "🏆 TOP ORO").strip()
            est = str(x.get("estado") or "HISTORIAL").strip()

            key = (mon, f_rad)
            if key not in mapa:
                mapa[key] = {
                    "moneda": mon,
                    "fecha_radar": f_rad,
                    "precio_radar": p_rad,
                    "categoria": cat,
                    "estado": est,
                }
            else:
                prev = mapa[key]
                if (prev.get("precio_radar", 0) or 0) <= 0 and p_rad > 0:
                    prev["precio_radar"] = p_rad
                if (not prev.get("categoria") or prev.get("categoria") == "🏆 TOP ORO") and cat and cat != "🏆 TOP ORO":
                    prev["categoria"] = cat
                if (not prev.get("estado") or prev.get("estado") == "HISTORIAL") and est and est != "HISTORIAL":
                    prev["estado"] = est
    return sorted(mapa.values(), key=lambda r: (r["fecha_radar"], r["moneda"]))


def cargar_semilla_backup_excel() -> list:
    if not os.path.exists(EXCEL_HISTORICO_BACKUP_FILE):
        return []
    wb_bk = None
    try:
        wb_bk = openpyxl.load_workbook(EXCEL_HISTORICO_BACKUP_FILE, read_only=True, data_only=True)
        return leer_detalle_operaciones_desde_wb(wb_bk)
    except Exception as e:
        print(f"[WARN] No se pudo leer {EXCEL_HISTORICO_BACKUP_FILE}: {e}")
        return []
    finally:
        if wb_bk is not None:
            wb_bk.close()


def sincronizar_radar_con_pre_explosion(radar_hist: list) -> list:
    en_disco = cargar_json(RADAR_HISTORIAL_FILE, [])
    if not isinstance(en_disco, list):
        en_disco = []
    en_backup = cargar_json(RADAR_BACKUP_FILE, [])
    if not isinstance(en_backup, list):
        en_backup = []

    estado_pe = cargar_json(ESTADO_PRE_EXP_FILE, {})
    fecha_pe = str(estado_pe.get("corte_vivo_art") or ahora_art().strftime("%Y-%m-%d"))[:10]
    nuevas_pe = []
    for item in estado_pe.get("activos", []):
        mon = normalizar_simbolo(item.get("coin") or item.get("symbol") or "")
        if not mon or not es_spot_puro(mon):
            continue
        cat = "3⭐⭐⭐ ROJO CERTIFICADO" if item.get("salto_verde_rojo") else "2⭐⭐ AMARILLO"
        nuevas_pe.append({
            "moneda": mon,
            "fecha_radar": fecha_pe,
            "precio_radar": float(item.get("precio") or 0),
            "categoria": cat,
            "estado": item.get("carril") or "PRE_EXPLOSION",
        })

    prev_total_disco = len(en_disco)
    prev_total_backup = len(en_backup)
    limpios = fusionar_y_deduplicar_radar([en_disco, en_backup, radar_hist, nuevas_pe])

    if len(limpios) < prev_total_disco:
        print(f"[GUARD] Bloqueada sobrescritura de {RADAR_HISTORIAL_FILE}: {prev_total_disco} -> {len(limpios)}")
        return en_disco

    guardar_json(RADAR_HISTORIAL_FILE, limpios, hacer_backup=True)
    if len(limpios) >= prev_total_backup and len(limpios) > 0:
        guardar_json(RADAR_BACKUP_FILE, limpios, hacer_backup=False)
    return limpios


def _binance_klines(par: str, interval: str = "5m", limit: int = 288) -> list:
    headers = {"User-Agent": "Mozilla/5.0", "Accept": "application/json"}
    endpoints = [
        "https://data-api.binance.vision/api/v3/klines",
        "https://api-gcp.binance.com/api/v3/klines",
        "https://api1.binance.com/api/v3/klines",
        "https://api.binance.com/api/v3/klines",
    ]
    for url in endpoints:
        try:
            r = requests.get(url, params={"symbol": par, "interval": interval, "limit": limit}, headers=headers, timeout=15)
            if r.status_code == 200:
                data = r.json()
                if isinstance(data, list) and data:
                    return data
        except Exception:
            continue
    return []


def _rsi_simple(closes: list, period: int = 14):
    if len(closes) <= period:
        return None
    gains = [max(closes[i] - closes[i - 1], 0.0) for i in range(1, len(closes))]
    losses = [max(closes[i - 1] - closes[i], 0.0) for i in range(1, len(closes))]
    ag = sum(gains[:period]) / period
    al = sum(losses[:period]) / period
    for i in range(period, len(gains)):
        ag = (ag * (period - 1) + gains[i]) / period
        al = (al * (period - 1) + losses[i]) / period
    if al == 0:
        return 100.0 if ag > 0 else 50.0
    return round(100.0 - (100.0 / (1.0 + ag / al)), 1)


def _bb_width_pct(closes: list, period: int = 20):
    if len(closes) < period:
        return None
    win = closes[-period:]
    mid = sum(win) / period
    if mid <= 0:
        return None
    std = math.sqrt(sum((x - mid) ** 2 for x in win) / period)
    return round(((mid + 2 * std) - (mid - 2 * std)) / mid * 100.0, 2)


def analizar_autopsia_5m(simbolo: str, btc_klines_5m: list, btc_map_5m: dict = None) -> dict:
    par = f"{normalizar_simbolo(simbolo)}USDT"
    kl5 = _binance_klines(par, "5m", limit=288)
    kl1h = _binance_klines(par, "1h", limit=48)
    if len(kl5) < 30:
        return {}

    closes5 = [float(k[4]) for k in kl5]
    highs5 = [float(k[2]) for k in kl5]
    vols5 = [float(k[5]) for k in kl5]
    takers5 = [float(k[9]) for k in kl5]

    base_p = float(kl5[0][1]) or closes5[0]
    if base_p <= 0:
        return {}

    idx_5 = next((i for i, h in enumerate(highs5) if (h - base_p) / base_p * 100 >= 5.0), None)
    idx_8 = next((i for i, h in enumerate(highs5) if (h - base_p) / base_p * 100 >= 8.0), None)
    idx_15 = next((i for i, h in enumerate(highs5) if (h - base_p) / base_p * 100 >= 15.5), None)
    idx_pico = max(range(len(highs5)), key=lambda i: highs5[i])
    idx_ign = idx_8 if idx_8 is not None else (idx_5 if idx_5 is not None else idx_pico)

    def _hora_art(idx):
        if idx is None or idx >= len(kl5):
            return "-"
        ts_ms = int(kl5[idx][0])
        return datetime.fromtimestamp(ts_ms / 1000.0, tz=timezone.utc).astimezone(ZONA_ART).strftime("%H:%M")

    pre_start = max(0, idx_ign - 24)
    pre_vols = vols5[pre_start:idx_ign] if idx_ign > pre_start else vols5[:idx_ign + 1]
    avg_vol_pre = (sum(pre_vols) / len(pre_vols)) if pre_vols else 0.0
    vol_mult_t0 = round(vols5[idx_ign] / avg_vol_pre, 2) if avg_vol_pre > 0 else None
    taker_pct_t0 = round((takers5[idx_ign] / vols5[idx_ign]) * 100.0, 1) if vols5[idx_ign] > 0 else None

    closes_pre5 = closes5[:max(20, idx_ign)]
    ma7 = sum(closes_pre5[-7:]) / 7 if len(closes_pre5) >= 7 else None
    ma25 = sum(closes_pre5[-25:]) / 25 if len(closes_pre5) >= 25 else None
    cruce_ma = "ALCISTA (MA7>MA25)" if (ma7 and ma25 and ma7 > ma25) else "COMPRIMIDA (MA7<=MA25)"
    rsi_5m_pre = _rsi_simple(closes_pre5, 14)

    bb_1h_pre = None
    rsi_1h_pre = None
    if len(kl1h) >= 22:
        closes1h = [float(k[4]) for k in kl1h[:-1]]
        bb_1h_pre = _bb_width_pct(closes1h, 20)
        rsi_1h_pre = _rsi_simple(closes1h, 14)

    btc_1h_pct = None
    if btc_map_5m and idx_ign < len(kl5):
        ts_t0 = int(kl5[idx_ign][0])
        b_now = btc_map_5m.get(ts_t0)
        b_prev = btc_map_5m.get(ts_t0 - 3600 * 1000)
        if b_now is not None and b_prev is not None and b_prev > 0:
            btc_1h_pct = round(((b_now - b_prev) / b_prev) * 100.0, 2)

    motivos = []
    if bb_1h_pre is not None and bb_1h_pre <= 7.5:
        motivos.append(f"COMPRESIÓN BB1H ({bb_1h_pre}%)")
    if vol_mult_t0 is not None and vol_mult_t0 >= 1.8:
        motivos.append(f"VOL 5M {vol_mult_t0}x")
    if taker_pct_t0 is not None and taker_pct_t0 >= 55.0:
        motivos.append(f"TAKER BUY {taker_pct_t0}%")
    if rsi_1h_pre is not None and 35 <= rsi_1h_pre <= 65:
        motivos.append(f"RSI1H {rsi_1h_pre}")
    if btc_1h_pct is not None:
        motivos.append(f"BTC 1H {btc_1h_pct:+.2f}%")

    return {
        "hora_quiebre_5": _hora_art(idx_5),
        "hora_quiebre_8": _hora_art(idx_8),
        "hora_quiebre_15": _hora_art(idx_15),
        "hora_pico": _hora_art(idx_pico),
        "precio_base_24h": round(base_p, 8),
        "precio_pico_24h": round(highs5[idx_pico], 8),
        "bb_1h_pre": bb_1h_pre,
        "vol_5m_mult_t0": vol_mult_t0,
        "taker_buy_t0": taker_pct_t0,
        "rsi_5m_pre": rsi_5m_pre,
        "rsi_1h_pre": rsi_1h_pre,
        "cruce_ma": cruce_ma,
        "btc_1h_pct": btc_1h_pct,
        "diagnostico": " + ".join(motivos) if motivos else "IMPULSO ESCALONADO SIN COMPRESIÓN EXTREMA",
    }


def actualizar_autopsia_viva(wb: openpyxl.Workbook, datos_hoy: list, fecha_hoy_str: str) -> dict:
    sheet_name = "AUTOPSIA_VIVA_GANADORAS"
    if sheet_name not in wb.sheetnames:
        wb.create_sheet(title=sheet_name)
    ws = wb[sheet_name]

    cache_previo = cargar_json(AUTOPSIA_CACHE_FILE, {})
    if not isinstance(cache_previo, dict):
        cache_previo = {}
    prev_keys = len(cache_previo)
    cache = dict(cache_previo)

    btc_kl5 = _binance_klines("BTCUSDT", "5m", limit=288) if datos_hoy else []
    btc_map_5m = {int(k[0]): float(k[4]) for k in btc_kl5} if btc_kl5 else {}

    for item in (datos_hoy or [])[:20]:
        mon = normalizar_simbolo(item.get("simbolo") or item.get("nombre") or "")
        if not mon or not es_spot_puro(mon):
            continue
        key = f"{fecha_hoy_str}|{mon}"
        if key not in cache:
            info = analizar_autopsia_5m(mon, btc_kl5, btc_map_5m=btc_map_5m)
            if info:
                cache[key] = info
                time.sleep(0.12)
        if key in cache:
            p_act = float(item.get("precio") or item.get("actual") or 0)
            p_pico = float(cache[key].get("precio_pico_24h") or p_act)
            p_base = float(cache[key].get("precio_base_24h") or p_act)
            cache[key]["precio_vivo"] = p_act
            cache[key]["pct_vivo"] = round(((p_act - p_base) / p_base) * 100.0, 2) if p_base > 0 else 0.0
            cache[key]["retroceso_pico_pct"] = round(((p_act - p_pico) / p_pico) * 100.0, 2) if p_pico > 0 else 0.0

    if len(cache) >= prev_keys:
        guardar_json(AUTOPSIA_CACHE_FILE, cache, hacer_backup=True)
    else:
        cache = cache_previo

    ws.delete_rows(1, ws.max_row + 5)
    ws.cell(1, 1, "AUTOPSIA VIVA DE MONEDAS GANADORAS • HORA EXACTA (ART) + GRÁFICOS PREVIOS + POR QUÉ GANÓ").font = Font(name="Arial", size=11, bold=True)
    ws.cell(2, 1, f"Actualizado: {ahora_art().strftime('%Y-%m-%d %H:%M:%S')} ART | Eventos auditados: {len(cache)}")

    headers = [
        "FECHA", "MONEDA", "HORA +5%", "HORA +8%", "HORA +15.5%", "HORA PICO",
        "BASE 24H", "PICO 24H", "ACTUAL VIVO", "% VIVO", "RETROCESO PICO %",
        "BB 1H PRE %", "VOL 5M T0 (x)", "TAKER BUY T0 %", "RSI 1H PRE",
        "CRUCE MA 5M", "BTC 1H EN T0 %", "POR QUÉ GANÓ (DIAGNÓSTICO)"
    ]
    for c_i, h in enumerate(headers, 1):
        ws.cell(3, c_i, h).font = Font(name="Arial", size=9, bold=True)

    r_out = 4
    for key in sorted(cache.keys(), reverse=True):
        if "|" not in key:
            continue
        f_s, mon = key.split("|", 1)
        d = cache[key]
        vals = [
            f_s, mon, d.get("hora_quiebre_5"), d.get("hora_quiebre_8"), d.get("hora_quiebre_15"), d.get("hora_pico"),
            d.get("precio_base_24h"), d.get("precio_pico_24h"), d.get("precio_vivo"), d.get("pct_vivo"), d.get("retroceso_pico_pct"),
            d.get("bb_1h_pre"), d.get("vol_5m_mult_t0"), d.get("taker_buy_t0"), d.get("rsi_1h_pre"),
            d.get("cruce_ma"), d.get("btc_1h_pct"), d.get("diagnostico"),
        ]
        for c_i, v in enumerate(vals, 1):
            ws.cell(r_out, c_i, v)
        r_out += 1
    return cache


def extraer_dias_desde_hojas_mensuales(wb: openpyxl.Workbook) -> dict:
    """Lee cualquier hoja <MES> <AÑO> y rescata bloques que hayan cruzado de año (ej. 1 ENERO en DICIEMBRE 2026)."""
    dias_extraidos = {}
    mes_a_num = {v: k for k, v in MESES_ES.items()}

    hojas_mensuales = []
    for nombre_hoja in wb.sheetnames:
        m = re.match(r"^([A-ZÁÉÍÓÚÑ]+)\s+(\d{4})$", nombre_hoja.strip().upper())
        if m and m.group(1) in mes_a_num:
            hojas_mensuales.append((nombre_hoja, mes_a_num[m.group(1)], int(m.group(2))))

    for nombre_hoja, mes_hoja_num, anio_hoja in hojas_mensuales:
        ws = wb[nombre_hoja]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                val = ws.cell(r, c).value
                if not isinstance(val, str) or " - " not in val:
                    continue
                partes = [p.strip().upper() for p in val.split(" - ", 1)]
                mes_txt, dia_sem_txt = partes[0], partes[1]
                if mes_txt not in mes_a_num or dia_sem_txt not in DIAS_SEMANA_ES.values():
                    continue
                dia_num_raw = ws.cell(r, c - 1).value if c > 1 else None
                try:
                    dia_num = int(dia_num_raw)
                    mes_bloque = mes_a_num[mes_txt]
                    if mes_hoja_num == 12 and mes_bloque == 1:
                        anio_bloque = anio_hoja + 1
                    elif mes_hoja_num == 1 and mes_bloque == 12:
                        anio_bloque = anio_hoja - 1
                    else:
                        anio_bloque = anio_hoja
                    fecha_dt = datetime(anio_bloque, mes_bloque, dia_num)
                except Exception:
                    continue
                f_str = fecha_dt.strftime("%Y-%m-%d")

                header_r = r + 1
                if header_r > ws.max_row:
                    continue
                col_nombre, col_base, col_actual, col_pct = c, c + 1, c + 2, c + 3

                registros = []
                rr = header_r + 1
                while rr <= ws.max_row:
                    cell_nom = ws.cell(rr, col_nombre).value
                    cell_base = ws.cell(rr, col_base).value
                    cell_act = ws.cell(rr, col_actual).value
                    cell_pct_obj = ws.cell(rr, col_pct)
                    cell_pct = cell_pct_obj.value
                    if cell_nom is None and cell_base is None and cell_act is None:
                        if rr > header_r + 20:
                            break
                        rr += 1
                        continue
                    if isinstance(cell_nom, str) and (" - " in cell_nom or cell_nom.strip().upper() == "NOMBRE"):
                        break
                    nom = normalizar_simbolo(cell_nom)
                    if not nom:
                        rr += 1
                        continue
                    try:
                        base_v = float(cell_base) if cell_base is not None else 0.0
                        act_v = float(cell_act) if cell_act is not None else 0.0
                        if base_v > 0 and act_v > 0:
                            pct_v = ((act_v - base_v) / base_v) * 100.0
                        elif cell_pct is not None:
                            pct_v = float(cell_pct)
                            if "%" in str(cell_pct_obj.number_format or ""):
                                pct_v *= 100.0
                        else:
                            pct_v = 0.0
                        registros.append({"nombre": nom, "base": base_v, "actual": act_v, "pct": round(pct_v, 4)})
                    except Exception:
                        pass
                    rr += 1

                if registros and (f_str not in dias_extraidos or len(registros) > len(dias_extraidos[f_str])):
                    dias_extraidos[f_str] = registros
    return dias_extraidos


def cargar_o_inicializar_workbook() -> openpyxl.Workbook:
    for candidato in [
        EXCEL_UNIFICADO_FILE,
        EXCEL_UNIFICADO_LEGACY_SPACE,
        EXCEL_UNIFICADO_LEGACY_SPACE_2,
    ]:
        if os.path.exists(candidato):
            return openpyxl.load_workbook(candidato)
    wb = openpyxl.Workbook()
    wb.active.title = "RESUMEN_EJECUTIVO"
    for h in HOJAS_UNIFICADAS[1:]:
        wb.create_sheet(title=h)
    return wb


def asegurar_hojas_unificadas(wb: openpyxl.Workbook):
    for h in HOJAS_UNIFICADAS:
        if h not in wb.sheetnames:
            wb.create_sheet(title=h)
    if "RESUMEN_EJECUTIVO" in wb.sheetnames and wb.sheetnames[0] != "RESUMEN_EJECUTIVO":
        ws_re = wb["RESUMEN_EJECUTIVO"]
        wb.remove(ws_re)
        wb._sheets.insert(0, ws_re)


def escribir_bloque_diario(ws, start_row: int, start_col: int, fecha_dt: datetime, lista_monedas: list):
    dia_num = fecha_dt.day
    mes_txt = MESES_ES[fecha_dt.month]
    dia_sem_txt = DIAS_SEMANA_ES[fecha_dt.weekday()]
    titulo_dia = f"{mes_txt} - {dia_sem_txt}"

    bold_font = Font(name="Arial", size=10, bold=True)
    header_font = Font(name="Arial", size=9, bold=True)
    data_font = Font(name="Arial", size=9, bold=False)
    thin_side = Side(style="thin", color="D0D7DE")
    borde = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.cell(start_row, start_col, dia_num).font = bold_font
    ws.cell(start_row, start_col + 1, titulo_dia).font = bold_font

    for idx, h_txt in enumerate(["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]):
        cell = ws.cell(start_row + 1, start_col + idx, h_txt)
        cell.font = header_font
        cell.border = borde
        cell.alignment = Alignment(horizontal="center" if idx in (0, 4) else "left")

    for offset in range(20):
        rr_clr = start_row + 2 + offset
        for cc_off in range(5):
            c_clr = ws.cell(rr_clr, start_col + cc_off)
            c_clr.value = None
            c_clr.border = Border()

    for i, item in enumerate(lista_monedas[:20], start=1):
        rr = start_row + 1 + i
        nom = normalizar_simbolo(item.get("nombre", ""))
        base = float(item.get("base", 0) or 0)
        actual = float(item.get("actual", 0) or 0)
        pct_dec = float(item.get("pct", 0) or 0) / 100.0

        c1 = ws.cell(rr, start_col, i)
        c2 = ws.cell(rr, start_col + 1, nom)
        c3 = ws.cell(rr, start_col + 2, base)
        c4 = ws.cell(rr, start_col + 3, actual)
        c5 = ws.cell(rr, start_col + 4, pct_dec)
        for cc in (c1, c2, c3, c4, c5):
            cc.font = data_font
            cc.border = borde
        c3.number_format = "0.000000" if base < 0.01 else "0.0000"
        c4.number_format = "0.000000" if actual < 0.01 else "0.0000"
        c5.number_format = "0.00%"


def escribir_resumen_semanal(ws, start_row: int, start_col: int, items_semana: list):
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row == start_row and rng.max_row == start_row and rng.min_col == start_col:
            ws.unmerge_cells(str(rng))

    fill_titulo = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    font_titulo = Font(name="Arial", size=9.5, bold=True, color="78350F")
    header_font = Font(name="Arial", size=9, bold=True)
    data_font = Font(name="Arial", size=9, bold=False)
    thin_side = Side(style="thin", color="D0D7DE")
    borde = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.cell(start_row, start_col, "RESUMEN SEMANAL").font = font_titulo
    for cc_off in range(5):
        ct = ws.cell(start_row, start_col + cc_off)
        ct.fill = fill_titulo
        ct.border = borde
        ct.alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row, end_column=start_col + 4)

    for idx, h_txt in enumerate(["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]):
        cell = ws.cell(start_row + 1, start_col + idx, h_txt)
        cell.font = header_font
        cell.border = borde
        cell.alignment = Alignment(horizontal="center" if idx in (0, 4) else "left")

    mejores_por_moneda = {}
    for it in items_semana:
        nom = normalizar_simbolo(it.get("nombre", ""))
        if not nom or not es_spot_puro(nom):
            continue
        pct_v = float(it.get("pct", 0) or 0)
        if nom not in mejores_por_moneda or pct_v > float(mejores_por_moneda[nom].get("pct", -9999)):
            mejores_por_moneda[nom] = {
                "nombre": nom,
                "base": float(it.get("base", 0) or 0),
                "actual": float(it.get("actual", 0) or 0),
                "pct": pct_v,
            }

    top_semana = sorted(mejores_por_moneda.values(), key=lambda x: x["pct"], reverse=True)[:20]
    for i, item in enumerate(top_semana, start=1):
        rr = start_row + 1 + i
        base, actual, pct_dec = item["base"], item["actual"], item["pct"] / 100.0
        c1 = ws.cell(rr, start_col, i)
        c2 = ws.cell(rr, start_col + 1, item["nombre"])
        c3 = ws.cell(rr, start_col + 2, base)
        c4 = ws.cell(rr, start_col + 3, actual)
        c5 = ws.cell(rr, start_col + 4, pct_dec)
        for cc in (c1, c2, c3, c4, c5):
            cc.font = data_font
            cc.border = borde
        c1.alignment = Alignment(horizontal="center")
        c3.number_format = "0.000000" if base < 0.01 else "0.0000"
        c4.number_format = "0.000000" if actual < 0.01 else "0.0000"
        c5.number_format = "0.0%"


def poblar_hojas_mensuales_dinamicas(wb: openpyxl.Workbook, dias_dict: dict, fecha_corte: datetime):
    """Separa estrictamente cada día en su pestaña <MES> <AÑO> (crea ENERO 2027, FEBRERO 2027, etc.)."""
    hoy_naive = fecha_corte.replace(tzinfo=None)

    meses_a_generar = {(hoy_naive.year, hoy_naive.month)}
    for f_str in dias_dict.keys():
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", f_str):
            continue
        dt = datetime.strptime(f_str, "%Y-%m-%d")
        if (dt.year, dt.month) >= (2026, 12):
            meses_a_generar.add((dt.year, dt.month))

    for anio, mes in sorted(meses_a_generar):
        nombre_hoja = f"{MESES_ES[mes]} {anio}"
        if nombre_hoja not in wb.sheetnames:
            ws = wb.create_sheet(title=nombre_hoja)
        else:
            ws = wb[nombre_hoja]

        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
        if ws.max_row > 0:
            ws.delete_rows(1, ws.max_row + 5)

        primer_dia = datetime(anio, mes, 1)
        ultimo_num = calendar.monthrange(anio, mes)[1]
        ultimo_dia_mes = datetime(anio, mes, ultimo_num)
        ultimo_visible = min(hoy_naive, ultimo_dia_mes) if (anio, mes) == (hoy_naive.year, hoy_naive.month) else ultimo_dia_mes

        prefijo_mes = f"{anio}-{mes:02d}-"
        total_regs_mes = sum(len(v) for k, v in dias_dict.items() if k.startswith(prefijo_mes))
        ws.cell(
            1, 1,
            f"MONEDAS GANADORAS • {nombre_hoja} (CIERRES DIARIOS: BASE 0% VS ACTUAL + RESUMEN SEMANAL • CORTE {total_regs_mes} / {ultimo_visible.strftime('%Y-%m-%d')})"
        ).font = Font(name="Arial", size=11, bold=True)

        lunes_inicio = primer_dia - timedelta(days=primer_dia.weekday())
        fin_grilla = ultimo_visible + timedelta(days=(6 - ultimo_visible.weekday()))

        semana_idx = 0
        cur_lunes = lunes_inicio
        while cur_lunes <= fin_grilla:
            start_row = 3 + (semana_idx * 24)
            items_semana = []
            for d_off in range(7):
                f_dt = cur_lunes + timedelta(days=d_off)
                if f_dt.month != mes or f_dt.year != anio:
                    continue
                f_str = f_dt.strftime("%Y-%m-%d")
                start_col = 1 + (d_off * 6)
                if f_str in dias_dict and dias_dict[f_str]:
                    escribir_bloque_diario(ws, start_row, start_col, f_dt, dias_dict[f_str])
                    items_semana.extend(dias_dict[f_str])
                elif f_dt <= ultimo_visible:
                    ws.cell(start_row, start_col, f_dt.day).font = Font(name="Arial", size=10, bold=True)
                    ws.cell(start_row, start_col + 1, f"{MESES_ES[f_dt.month]} - {DIAS_SEMANA_ES[f_dt.weekday()]}").font = Font(name="Arial", size=10, bold=True)
            if items_semana:
                escribir_resumen_semanal(ws, start_row, 43, items_semana)
            semana_idx += 1
            cur_lunes += timedelta(days=7)


def recalcular_hojas_analiticas(wb: openpyxl.Workbook, dias_dict: dict, radar_hist: list, ahora_dt: datetime):
    asegurar_hojas_unificadas(wb)

    registros_por_mes = {}
    todas_las_monedas_stats = {}

    for f_str, lista in sorted(dias_dict.items()):
        try:
            dt = datetime.strptime(f_str, "%Y-%m-%d")
        except Exception:
            continue
        mes_clave = f"{MESES_ES[dt.month]} {dt.year}"
        registros_por_mes.setdefault(mes_clave, {"dias": set(), "items": []})
        registros_por_mes[mes_clave]["dias"].add(f_str)

        for item in lista:
            nom = normalizar_simbolo(item.get("nombre", ""))
            if not nom:
                continue
            base = float(item.get("base", 0) or 0)
            actual = float(item.get("actual", 0) or 0)
            pct = float(item.get("pct", 0) or 0)
            spot = es_spot_puro(nom)
            registros_por_mes[mes_clave]["items"].append({
                "fecha": f_str, "nombre": nom, "base": base, "actual": actual, "pct": pct, "spot": spot,
            })

            st = todas_las_monedas_stats.setdefault(nom, {
                "moneda": nom, "tipo": "SPOT_PURO" if spot else "NO_SPOT",
                "veces_win": 0, "primera_win": f_str, "ult_win": f_str,
                "precios_base": [], "precios_actual": [], "pcts": [], "fechas_win": [],
            })
            st["veces_win"] += 1
            st["primera_win"] = min(st["primera_win"], f_str)
            st["ult_win"] = max(st["ult_win"], f_str)
            if base > 0:
                st["precios_base"].append(base)
            if actual > 0:
                st["precios_actual"].append(actual)
            st["pcts"].append(pct)
            st["fechas_win"].append((f_str, pct, actual))

    ws_comp = wb["COMPARATIVA_MENSUAL"]
    ws_comp.delete_rows(1, ws_comp.max_row + 5)
    ws_comp.cell(1, 1, "RESUMEN COMPARATIVO POR MES • CIERRES DIARIOS GANADORAS").font = Font(name="Arial", size=11, bold=True)
    for c_i, h in enumerate([
        "MES", "DÍAS AUDITADOS", "REGISTROS TOTALES", "MONEDAS ÚNICAS",
        "SPOT PURO / NO SPOT", "PROMEDIO SUBIDA %", "MEDIANA SUBIDA %", "MÁXIMA SUBIDA %"
    ], 1):
        ws_comp.cell(3, c_i, h).font = Font(name="Arial", size=10, bold=True)

    todos_pcts = []
    total_dias = total_regs = total_spot = total_nospot = 0
    total_monedas_unicas = set()
    orden_meses = [m for m in ["NOVIEMBRE 2026", "DICIEMBRE 2026"] if m in registros_por_mes] + [
        m for m in sorted(registros_por_mes.keys()) if m not in ("NOVIEMBRE 2026", "DICIEMBRE 2026")
    ]
    row_c = 4
    for m_clave in orden_meses:
        info = registros_por_mes[m_clave]
        items = info["items"]
        pcts = [x["pct"] for x in items]
        unicas = {x["nombre"] for x in items}
        n_spot = sum(1 for x in items if x["spot"])
        n_nospot = len(items) - n_spot
        ws_comp.cell(row_c, 1, m_clave)
        ws_comp.cell(row_c, 2, len(info["dias"]))
        ws_comp.cell(row_c, 3, len(items))
        ws_comp.cell(row_c, 4, len(unicas))
        ws_comp.cell(row_c, 5, f"{n_spot} / {n_nospot}")
        ws_comp.cell(row_c, 6, round(statistics.mean(pcts), 2) if pcts else 0.0)
        ws_comp.cell(row_c, 7, round(statistics.median(pcts), 2) if pcts else 0.0)
        ws_comp.cell(row_c, 8, round(max(pcts), 2) if pcts else 0.0)
        todos_pcts.extend(pcts)
        total_dias += len(info["dias"])
        total_regs += len(items)
        total_monedas_unicas.update(unicas)
        total_spot += n_spot
        total_nospot += n_nospot
        row_c += 1

    ws_comp.cell(row_c, 1, "TOTAL / CONSOLIDADO").font = Font(name="Arial", size=10, bold=True)
    ws_comp.cell(row_c, 2, total_dias)
    ws_comp.cell(row_c, 3, total_regs)
    ws_comp.cell(row_c, 4, len(total_monedas_unicas))
    ws_comp.cell(row_c, 5, f"{total_spot} / {total_nospot}")
    ws_comp.cell(row_c, 6, round(statistics.mean(todos_pcts), 2) if todos_pcts else 0.0)
    ws_comp.cell(row_c, 7, round(statistics.median(todos_pcts), 2) if todos_pcts else 0.0)
    ws_comp.cell(row_c, 8, round(max(todos_pcts), 2) if todos_pcts else 0.0)

    ws_det = wb["DETALLE_OPERACIONES"]
    ws_param = wb["PARAMETROS_RADAR"]

    existentes_det = leer_detalle_operaciones_desde_wb(wb)
    radar_final = fusionar_y_deduplicar_radar([existentes_det, radar_hist])
    if len(radar_final) < len(existentes_det):
        radar_final = existentes_det

    wins_por_moneda = {nom: sorted(st["fechas_win"], key=lambda x: x[0]) for nom, st in todas_las_monedas_stats.items()}

    def buscar_win_posterior(mon: str, f_rad_str: str):
        for f_w, pct_w, p_w in wins_por_moneda.get(mon, []):
            if f_w >= f_rad_str:
                return (f_w, pct_w, p_w)
        return None

    aciertos = aciertos_mismo_dia = pendientes = expiradas = 0
    demoras_acierto, subidas_dia_ganadora = [], []

    if radar_final:
        ws_det.delete_rows(1, ws_det.max_row + 5)
        for c_i, h in enumerate([
            "MONEDA", "TIPO", "CATEGORÍA", "FECHA RADAR", "PRECIO RADAR",
            "ESTADO", "FECHA GANADORA", "PRECIO GANADORA", "SUBIDA DESDE RADAR %",
            "RESULTADO DESDE RADAR", "SUBIDA DÍA GANADORA %", "DÍAS DEMORA (ACIERTO)",
            "DÍAS ESPERA (PEND/EXP)"
        ], 1):
            ws_det.cell(1, c_i, h).font = Font(name="Arial", size=10, bold=True)

        r_idx = 2
        for entry in radar_final:
            mon = normalizar_simbolo(entry.get("moneda") or entry.get("simbolo") or "")
            if not mon or not es_spot_puro(mon):
                continue
            cat = entry.get("categoria") or "🏆 TOP ORO"
            f_rad = str(entry.get("fecha_radar") or entry.get("fecha") or ahora_dt.strftime("%Y-%m-%d"))[:10]
            p_rad = float(entry.get("precio_radar") or entry.get("precio") or 0)
            win_info = buscar_win_posterior(mon, f_rad)

            f_gan = p_gan = sub_radar = res_radar = sub_dia_gan = dias_dem = dias_esp = ""
            dt_rad = datetime.strptime(f_rad, "%Y-%m-%d") if re.match(r"^\d{4}-\d{2}-\d{2}$", f_rad) else ahora_dt.replace(tzinfo=None)
            win_valido = False

            if win_info:
                f_gan_tmp, pct_gan, precio_gan = win_info
                dem = (datetime.strptime(f_gan_tmp, "%Y-%m-%d") - dt_rad).days
                if dem >= 0:
                    win_valido = True
                    f_gan, p_gan = f_gan_tmp, precio_gan
                    sub_dia_gan = round(pct_gan, 2)
                    subidas_dia_ganadora.append(pct_gan)
                    dias_dem = dem
                    if dem > 0:
                        estado = "ACIERTO"
                        aciertos += 1
                        demoras_acierto.append(dem)
                    else:
                        estado = "ACIERTO_MISMO_DIA"
                        aciertos_mismo_dia += 1
                    if p_rad > 0 and precio_gan > 0:
                        sub_r = ((precio_gan - p_rad) / p_rad) * 100.0
                        sub_radar = round(sub_r, 2)
                        res_radar = "GANANCIA DESDE RADAR" if sub_r >= 0 else "REBOTE TRAS CAÍDA"
                    else:
                        sub_radar = 0.0
                        res_radar = "GANANCIA DESDE RADAR"

            if not win_valido:
                edad = max(0, (ahora_dt.replace(tzinfo=None) - dt_rad).days)
                dias_esp = edad
                if edad <= VENTANA_MADURACION_RADAR_DIAS:
                    estado = "PENDIENTE"
                    pendientes += 1
                else:
                    estado = f"EXPIRADA (>{VENTANA_MADURACION_RADAR_DIAS}d)"
                    expiradas += 1

            for c_i, val in enumerate([mon, "SPOT_PURO", cat, f_rad, p_rad, estado, f_gan, p_gan, sub_radar, res_radar, sub_dia_gan, dias_dem, dias_esp], 1):
                ws_det.cell(r_idx, c_i, val)
            r_idx += 1

        total_det = aciertos + aciertos_mismo_dia + pendientes + expiradas
        cerradas = aciertos + expiradas
        efectividad = f"{(aciertos / cerradas * 100):.1f}%" if (cerradas > 0 and expiradas > 0) else ("En maduración (0 exp)" if cerradas > 0 else "0.0%")
        conversion = f"{(aciertos / total_det * 100):.1f}%" if total_det > 0 else "0.0%"
        prom_dem = f"{statistics.mean(demoras_acierto):.1f} días" if demoras_acierto else "0.0 días"
        med_dem = f"{statistics.median(demoras_acierto):.1f} días" if demoras_acierto else "0.0 días"
        p75_dem = f"{float(sorted(demoras_acierto)[min(len(demoras_acierto) - 1, max(0, math.ceil(0.75 * len(demoras_acierto)) - 1))]):.1f} días" if demoras_acierto else "0.0 días"

        t0_10 = sum(1 for d in demoras_acierto if 0 <= d <= 10)
        t11_25 = sum(1 for d in demoras_acierto if 11 <= d <= 25)
        t26_45 = sum(1 for d in demoras_acierto if 26 <= d <= 45)
        t45p = sum(1 for d in demoras_acierto if d > 45)
        prom_sub_gan = f"+{statistics.mean(subidas_dia_ganadora):.1f}%" if subidas_dia_ganadora else "+0.0%"

        ws_param.delete_rows(1, ws_param.max_row + 5)
        ws_param.cell(1, 1, "AUDITORÍA REALIDAD: RADAR PRE-EXPLOSIÓN -> MONEDA GANADORA").font = Font(name="Arial", size=11, bold=True)
        ws_param.cell(2, 1, f"Actualizado: {ahora_dt.strftime('%Y-%m-%d %H:%M')} ART")
        for c_i, h in enumerate(["Parámetro Evaluado", "Valor Real", "Interpretación Táctica"], 1):
            ws_param.cell(4, c_i, h).font = Font(name="Arial", size=10, bold=True)

        filas_param = [
            ("Total Monedas Detectadas en Radar", total_det, "Universo auditado desde Cazador Táctico & Pre-Explosión"),
            ("Aciertos Confirmados (>0 días anticipación)", aciertos, "Monedas que ganaron en fecha POSTERIOR al radar"),
            ("Aciertos Mismo Día (0d sin anticipación)", aciertos_mismo_dia, "Detectadas el mismo día del movimiento"),
            ("En Seguimiento Activo (<= 10 días)", pendientes, "Aún dentro de la ventana de maduración"),
            ("Expiradas (> 10 días sin ganar)", expiradas, "Señales cerradas fuera de ventana de 10d"),
            ("Efectividad sobre Señales Cerradas (>0d)", efectividad, "Aciertos (>0d) / (Aciertos (>0d) + Expiradas >10d)"),
            ("Conversión Real sobre Universo Total (>0d)", conversion, "Aciertos (>0d) / Total Monedas Auditadas"),
            ("TIEMPO PROMEDIO DE DEMORA (Aciertos >0d)", prom_dem, "Calculado exclusivamente sobre ACIERTO con demora >0d"),
            ("MEDIANA DE DEMORA (Aciertos >0d)", med_dem, "Tiempo típico (P50) en ACIERTO con demora >0d"),
            ("PERCENTIL 75 DE DEMORA (Aciertos >0d)", p75_dem, "Ventana cubierta en el 75% de los aciertos >0d"),
            ("DISTRIBUCIÓN DE DEMORA POR TRAMOS", f"1-10d: {t0_10} | 11-25d: {t11_25} | 26-45d: {t26_45} | >45d: {t45p}", "Conteo de aciertos según días desde radar hasta ganadora"),
            ("Subida Promedio al Convertirse en Ganadora", prom_sub_gan, "Rendimiento promedio en el día de explosión"),
        ]
        for idx_p, (p_nom, p_val, p_int) in enumerate(filas_param, start=5):
            ws_param.cell(idx_p, 1, p_nom)
            ws_param.cell(idx_p, 2, p_val)
            ws_param.cell(idx_p, 3, p_int)

    ws_cruce = wb["CRUCE_Y_PATRONES"]
    ws_ia = wb["ASISTENTE_IA_GANADORAS"]

    radar_first_date = {}
    for rr in range(2, ws_det.max_row + 1):
        m_val = normalizar_simbolo(ws_det.cell(rr, 1).value)
        f_val = str(ws_det.cell(rr, 4).value or "").strip()[:10]
        if m_val and re.match(r"^\d{4}-\d{2}-\d{2}$", f_val):
            radar_first_date[m_val] = min(f_val, radar_first_date.get(m_val, f_val))

    ws_cruce.delete_rows(1, ws_cruce.max_row + 5)
    ws_cruce.cell(1, 1, "CRUCE GANADORAS VS PRE-EXPLOSIÓN • PRECIOS BASE/MÍN/MÁX, LATERALIZACIÓN Y ANTICIPACIÓN").font = Font(name="Arial", size=11, bold=True)
    for c_i, h in enumerate([
        "MONEDA", "TIPO", "VECES WIN", "1ª WIN", "ÚLT. WIN", "$ BASE", "$ MÍNIMO",
        "$ MÁXIMO", "$ ACTUAL", "POS. RANGO", "ESTADO ESTRUCTURA", "EN RADAR PRE-EXP",
        "1ª FECHA RADAR", "ANTICIPACIÓN", "SECUENCIA COLORES", "PROB. REBOTE"
    ], 1):
        ws_cruce.cell(3, c_i, h).font = Font(name="Arial", size=10, bold=True)

    monedas_ordenadas = sorted(todas_las_monedas_stats.values(), key=lambda x: (-x["veces_win"], x["moneda"]))
    r_cruce = 4
    ia_rows = []
    hoy_dt_naive = ahora_dt.replace(tzinfo=None)

    for st in monedas_ordenadas:
        mon, tipo, veces = st["moneda"], st["tipo"], st["veces_win"]
        w1, w_ult = st["primera_win"], st["ult_win"]
        p_base = st["precios_base"][0] if st["precios_base"] else (st["precios_actual"][0] if st["precios_actual"] else 0.0)
        todos_precios = st["precios_base"] + st["precios_actual"]
        p_min = min(todos_precios) if todos_precios else 0.0
        p_max = max(todos_precios) if todos_precios else 0.0
        ult_orden = sorted(st["fechas_win"], key=lambda x: x[0])
        p_act = ult_orden[-1][2] if ult_orden and ult_orden[-1][2] > 0 else (st["precios_actual"][-1] if st["precios_actual"] else p_base)
        hoy_pct = ult_orden[-1][1] if ult_orden else 0.0
        pos_rango = round((p_act - p_min) / (p_max - p_min), 3) if p_max > p_min else 0.0

        dias_desde_ult = (hoy_dt_naive - datetime.strptime(w_ult, "%Y-%m-%d")).days if re.match(r"^\d{4}-\d{2}-\d{2}$", w_ult) else 999
        activa_reciente = dias_desde_ult <= VENTANA_COMPRIMIDA_RECIENTE_DIAS

        if pos_rango >= 0.80:
            estado_est = "🚀 IMPULSO / EXPANSIÓN" if hoy_pct >= 5 else "⚠️ ZONA ALTA / CONSOLIDANDO"
        elif pos_rango <= 0.20:
            estado_est = "🔄 LATERALIZANDO EN PISO"
        else:
            estado_est = "📉 EN RETROCESO"

        en_radar = "✅ SÍ" if mon in radar_first_date else "➖ NO"
        f_rad_1 = radar_first_date.get(mon, "-")
        antic = "-"
        if f_rad_1 != "-":
            d_ant = (datetime.strptime(w1, "%Y-%m-%d") - datetime.strptime(f_rad_1, "%Y-%m-%d")).days
            antic = f"{d_ant}d antes" if d_ant > 0 else ("0d (Mismo día)" if d_ant == 0 else f"Post-win ({abs(d_ant)}d)")

        sec_col = "✅ CERRADA_GANADORA_V82" if mon in radar_first_date else ("RECLASIFICADA_TARDIA" if hoy_pct >= UMBRAL_RECLASIFICACION_TARDIA_PCT else "Fuera de radar previo")
        prob_reb = f"{min(95, max(60, 68 + veces * 6))}%" if tipo == "SPOT_PURO" else "-"

        for c_i, val in enumerate([mon, tipo, veces, w1, w_ult, p_base, p_min, p_max, p_act, pos_rango, estado_est, en_radar, f_rad_1, antic, sec_col, prob_reb], 1):
            ws_cruce.cell(r_cruce, c_i, val)
        r_cruce += 1

        max_mes_pct = round(max(st["pcts"]), 2) if st["pcts"] else 0.0
        retroceso_pico = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0
        puntaje = 11 + (veces * 6) + (5 if tipo == "SPOT_PURO" else 0) + (8 if activa_reciente else 0)

        if tipo != "SPOT_PURO":
            estado_tac, accion, dictamen = "FILTRO_NO_SPOT_PURO", "EXCLUIR_OPERATIVA_SPOT", "Ticker no Spot puro; excluir de entradas Spot USDT."
        elif not activa_reciente:
            estado_tac, accion, dictamen = "HISTORICA_FUERA_VENTANA", "SOLO_REFERENCIA", f"Última win hace {dias_desde_ult}d (>{VENTANA_COMPRIMIDA_RECIENTE_DIAS}d)."
        elif retroceso_pico <= -25.0:
            estado_tac, accion, dictamen = "REINCIDENTE_RETROCESO_PROFUNDO", "VIGILAR_PISO_NO_APURAR", f"Retroceso profundo ({retroceso_pico:.1f}%); vigilar piso y volumen."
        elif hoy_pct >= 15.0:
            estado_tac, accion, dictamen = "IMPULSO_EXTENDIDO", "NO_PERSEGUIR_ESPERAR_RETEST", f"Subida extendida (+{hoy_pct:.1f}%); esperar apoyo."
        elif veces >= 2:
            estado_tac, accion, dictamen = "REINCIDENTE_EN_DESCANSO", "VIGILAR_APOYO_SOPORTE", f"Reincidente ({veces}x, máx +{max_mes_pct:.2f}%); vigilar apoyo."
        else:
            estado_tac, accion, dictamen = "GANADORA_PUNTUAL", "OBSERVAR_CONTINUIDAD", f"Aparición puntual (+{max_mes_pct:.2f}%); validar volumen."

        ia_rows.append((puntaje, veces, [
            mon, tipo, veces, 1 if activa_reciente else 0, round(max_mes_pct / 100.0, 4),
            p_act, round(hoy_pct / 100.0, 4), round(retroceso_pico / 100.0, 4),
            puntaje, estado_tac, accion, dictamen
        ]))

    ia_rows.sort(key=lambda x: (-x[0], -x[1], x[2][0]))
    ws_ia.delete_rows(1, ws_ia.max_row + 5)
    ws_ia.cell(1, 1, "ASISTENTE IA • ETAPA MONEDAS GANADORAS (REINCIDENCIA MENSUAL + SEGUNDA OLA + REPORTE MATRIZ)").font = Font(name="Arial", size=11, bold=True)
    ws_ia.cell(2, 1, f"Diagnóstico Global IA ({ahora_dt.strftime('%Y-%m-%d %H:%M:%S')} ART): Universo consolidado de {len(monedas_ordenadas)} monedas en libro unificado.")
    for c_i, h in enumerate([
        "MONEDA", "TIPO", "VECES MES", "ACTIVA_14D", "MÁX MES %", "ACTUAL $",
        "HOY %", "RETROCESO PICO %", "PUNTAJE MATRIZ", "ESTADO TÁCTICO", "ACCIÓN SUGERIDA", "DICTAMEN ASISTENTE IA"
    ], 1):
        ws_ia.cell(4, c_i, h).font = Font(name="Arial", size=10, bold=True)

    for idx_ia, (_, _, row_vals) in enumerate(ia_rows[:40], start=5):
        for c_i, val in enumerate(row_vals, 1):
            cell = ws_ia.cell(idx_ia, c_i, val)
            if c_i in (5, 7, 8) and isinstance(val, (int, float)):
                cell.number_format = "0.00%"


def _construir_mapa_radar_unificado(wb: openpyxl.Workbook, radar_hist: list) -> dict:
    radar_map = {}
    if isinstance(radar_hist, list):
        for r in radar_hist:
            m = normalizar_simbolo(r.get("moneda") or r.get("simbolo") or "")
            if m and es_spot_puro(m):
                f_r = str(r.get("fecha_radar") or r.get("fecha") or "")[:10]
                if m not in radar_map or (f_r and f_r < str(radar_map[m].get("fecha_radar") or "9999")):
                    radar_map[m] = r
    return radar_map


def _vinetas_aparicion(fecha_str: str, item: dict, win_n: int, win_tot: int, prev_info, radar_info, autopsia_info):
    base = float(item.get("base", 0) or 0)
    actual = float(item.get("actual", 0) or 0)
    pct = float(item.get("pct", 0) or 0)
    prev_txt = f"{prev_info[0]}d (var {prev_info[1]}%)" if prev_info else "Sin win previo"
    v_hist = f"• Win {win_n}/{win_tot} ({fecha_str}) | Base {fmt_precio(base)} -> Cierre {fmt_precio(actual)} (+{pct:.2f}%)\n• Ritmo vs win previo: {prev_txt}"

    if radar_info:
        f_rad = str(radar_info.get("fecha_radar") or "-")[:10]
        p_rad = radar_info.get("precio_radar") or "-"
        est_rad = radar_info.get("estado") or "EN RADAR"
        v_rad = f"• En Radar Pre-Explosión: ✅ SÍ ({f_rad} @ {fmt_precio(p_rad)})\n• Estado radar: {est_rad}"
        v_buy = f"• Cuándo comprar: Rebote / retesteo en zona de radar\n• Dónde comprar: Entre {fmt_precio(base)} y {fmt_precio(p_rad)}\n• Regla: Escalonar cebos con volumen 5m/15m"
    else:
        v_rad = "• En Radar Pre-Explosión: ➖ NO\n• Sin detección previa en radar"
        v_buy = f"• Cuándo comprar: Tras retroceso y apoyo\n• Dónde comprar: Por debajo de base {fmt_precio(base)}\n• Regla: Validar 1H/4H antes de entrar"

    if autopsia_info:
        v_graf = (
            f"• Quiebre (ART): +5% {autopsia_info.get('hora_quiebre_5', '-')} | "
            f"+8% {autopsia_info.get('hora_quiebre_8', '-')} | Pico {autopsia_info.get('hora_pico', '-')}\n"
            f"• Por qué ganó: {autopsia_info.get('diagnostico', '-')}"
        )
    else:
        v_graf = "• Gráficos 5m–1D: Sin autopsia 5m guardada\n• Estado continuo: Activo"
    return v_hist, v_rad, v_buy, v_graf


def actualizar_vinetas_continuas(wb: openpyxl.Workbook, dias_dict: dict, radar_hist: list, autopsia_cache: dict = None):
    for h_name in ["VINETAS_HISTORIAL_GANADORAS", "VINETAS_PERFIL_MONEDA"]:
        if h_name not in wb.sheetnames:
            wb.create_sheet(title=h_name)

    radar_map = _construir_mapa_radar_unificado(wb, radar_hist)
    acache = autopsia_cache if isinstance(autopsia_cache, dict) else {}

    ws_vh = wb["VINETAS_HISTORIAL_GANADORAS"]
    ws_vh.delete_rows(1, ws_vh.max_row + 5)
    ws_vh.cell(1, 1, "HISTORIAL CONTINUO DE MONEDAS GANADORAS EN VIÑETAS").font = Font(name="Arial", size=11, bold=True)
    for c_i, h in enumerate([
        "DÍA ATRÁS", "FECHA", "MONEDA", "TIPO", "SUBIDA %",
        "HISTORIAL Y CICLO (VIÑETAS)", "CRUCE PRE-EXPLOSIÓN (VIÑETAS)",
        "CUÁNDO Y DÓNDE COMPRAR EN REBOTE (VIÑETAS)", "GRÁFICOS 5m–1D Y AUTOPSIA (VIÑETAS)"
    ], 1):
        ws_vh.cell(3, c_i, h).font = Font(name="Arial", size=10, bold=True)

    apariciones_mon = {}
    for f_str in sorted(dias_dict.keys()):
        for it in dias_dict[f_str]:
            m = normalizar_simbolo(it.get("nombre", ""))
            if m:
                apariciones_mon.setdefault(m, []).append((f_str, it))

    fila_h = 4
    fechas_desc = sorted(dias_dict.keys(), reverse=True)
    for idx_dia, f_str in enumerate(fechas_desc, start=1):
        for it in sorted(dias_dict[f_str], key=lambda x: float(x.get("pct", 0) or 0)):
            m = normalizar_simbolo(it.get("nombre", ""))
            if not m:
                continue
            hist_m = apariciones_mon.get(m, [])
            win_tot = len(hist_m)
            win_n = next((i + 1 for i, (fd, _) in enumerate(hist_m) if fd == f_str), 1)
            prev_info = None
            if win_n > 1:
                f_prev, it_prev = hist_m[win_n - 2]
                d_p = (datetime.strptime(f_str, "%Y-%m-%d") - datetime.strptime(f_prev, "%Y-%m-%d")).days
                p_prev = float(it_prev.get("actual", 0) or 0)
                p_act = float(it.get("actual", 0) or 0)
                prev_info = (d_p, round(((p_act - p_prev) / p_prev) * 100.0, 2) if p_prev > 0 else "-")

            vh, vr, vb, vg = _vinetas_aparicion(f_str, it, win_n, win_tot, prev_info, radar_map.get(m), acache.get(f"{f_str}|{m}"))
            vals = [idx_dia, f_str, m, "SPOT_PURO" if es_spot_puro(m) else "NO_SPOT", float(it.get("pct", 0) or 0) / 100.0, vh, vr, vb, vg]
            for c_i, val in enumerate(vals, 1):
                cell = ws_vh.cell(fila_h, c_i, val)
                if c_i in (6, 7, 8, 9):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                if c_i == 5:
                    cell.number_format = "+0.00%;-0.00%;0.00%"
            ws_vh.row_dimensions[fila_h].height = 46
            fila_h += 1

    ws_vp = wb["VINETAS_PERFIL_MONEDA"]
    ws_vp.delete_rows(1, ws_vp.max_row + 5)
    ws_vp.cell(1, 1, "PERFIL POR MONEDA EN VIÑETAS (HISTORIAL + PRE-EXPLOSIÓN + REBOTE)").font = Font(name="Arial", size=11, bold=True)
    for c_i, h in enumerate([
        "N°", "MONEDA", "TIPO", "TOTAL WINS", "ÚLT. WIN",
        "RESUMEN HISTORIAL (VIÑETAS)", "CRUCE PRE-EXPLOSIÓN Y ZONA DE COMPRA (VIÑETAS)"
    ], 1):
        ws_vp.cell(3, c_i, h).font = Font(name="Arial", size=10, bold=True)

    perfiles = []
    for m, hist_m in apariciones_mon.items():
        hist_ord = sorted(hist_m, key=lambda x: x[0])
        f_1ra, f_ult = hist_ord[0][0], hist_ord[-1][0]
        pcts = [float(it.get("pct", 0) or 0) for _, it in hist_ord]
        bases = [float(it.get("base", 0) or 0) for _, it in hist_ord if float(it.get("base", 0) or 0) > 0]
        actuals = [float(it.get("actual", 0) or 0) for _, it in hist_ord if float(it.get("actual", 0) or 0) > 0]
        precios_ref = bases + actuals
        p_min = min(precios_ref) if precios_ref else 0.0
        prom_pct = statistics.mean(pcts) if pcts else 0.0
        perfiles.append((len(hist_ord), f_ult, m, f_1ra, prom_pct, p_min))

    perfiles.sort(key=lambda x: (-x[0], x[1], x[2]))
    for idx_p, (tot_w, f_ult, m, f_1ra, prom_pct, p_min) in enumerate(perfiles, start=1):
        rr = 3 + idx_p
        r_info = radar_map.get(m)
        res_hist = (
            f"• Wins: {tot_w} | Rango: {f_1ra} -> {f_ult}\n"
            f"• Suba promedio: +{prom_pct:.2f}% | Mínimo ref.: {fmt_precio(p_min)}"
        )
        if r_info:
            f_rad = str(r_info.get("fecha_radar") or "-")[:10]
            p_rad = r_info.get("precio_radar") or 0
            res_cruce = (
                f"• Radar Pre-Explosión: ✅ SÍ ({f_rad} @ {fmt_precio(p_rad)})\n"
                f"• Rebote / Compra: Vigilar apoyo cerca de {fmt_precio(p_min)} tras retroceso y confirmar volumen en 5m/15m"
            )
        else:
            res_cruce = (
                f"• Radar Pre-Explosión: ➖ NO\n"
                f"• Rebote / Compra: Vigilar apoyo cerca de {fmt_precio(p_min)} tras retroceso y confirmar volumen en 5m/15m"
            )

        vals = [idx_p, m, "SPOT_PURO" if es_spot_puro(m) else "NO_SPOT", tot_w, f_ult, res_hist, res_cruce]
        for c_i, val in enumerate(vals, 1):
            cell = ws_vp.cell(rr, c_i, val)
            if c_i in (6, 7):
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_vp.row_dimensions[rr].height = 38


def actualizar_espejo_mensual(
    wb: openpyxl.Workbook,
    dias_dict: dict,
    radar_hist: list,
    autopsia_cache: dict,
    log_entries: list,
    ahora_dt: datetime,
):
    """Regenera dinámicamente <MES> <AÑO>_ESPEJO desde el día 1 hasta el último día disponible."""
    sheet_name = f"{MESES_ES[ahora_dt.month]} {ahora_dt.year}_ESPEJO"
    if sheet_name not in wb.sheetnames:
        if "DICIEMBRE 2026_ESPEJO" in wb.sheetnames and ahora_dt.month == 12 and ahora_dt.year == 2026:
            sheet_name = "DICIEMBRE 2026_ESPEJO"
        else:
            wb.create_sheet(title=sheet_name)
    ws = wb[sheet_name]
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
    if ws.max_row > 0:
        ws.delete_rows(1, ws.max_row + 5)

    prefijo_mes = f"{ahora_dt.year}-{ahora_dt.month:02d}-"
    fechas_mes = sorted([f for f in dias_dict.keys() if f.startswith(prefijo_mes) and dias_dict.get(f)])
    if not fechas_mes:
        return
    ultimo_dia_num = max(int(f.split("-")[2]) for f in fechas_mes)

    radar_por_mon = {}
    for r in (radar_hist or []):
        m = normalizar_simbolo(r.get("moneda") or "")
        if m:
            radar_por_mon.setdefault(m, []).append(r)

    pg_por_fecha_mon = {}
    for e in (log_entries or []):
        fc = str(e.get("fecha_corte") or "")[:10]
        m = normalizar_simbolo(e.get("moneda") or "")
        if fc and m:
            pg_por_fecha_mon[(fc, m)] = e

    acache = autopsia_cache if isinstance(autopsia_cache, dict) else {}

    navy = PatternFill("solid", fgColor="0F172A")
    slate_hdr = PatternFill("solid", fgColor="1E3A5F")
    teal = PatternFill("solid", fgColor="0F766E")
    sub_fill = PatternFill("solid", fgColor="F1F5F9")
    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    white = PatternFill("solid", fgColor="FFFFFF")
    thin = Side(border_style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    f_title = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    f_sub = Font(name="Arial", size=9, italic=True, color="475569")
    f_th = Font(name="Arial", size=8.5, bold=True, color="FFFFFF")
    f_td = Font(name="Arial", size=8.5, color="0F172A")
    f_td_b = Font(name="Arial", size=8.5, bold=True, color="0F172A")

    ws.merge_cells("A1:T1")
    c1 = ws.cell(1, 1, f"ESPEJO {MESES_ES[ahora_dt.month]} {ahora_dt.year} • COMPLETO POR DÍA (1 AL {ultimo_dia_num}) • ETAPAS 0 A 6 + % DE CERTEZA DIARIO")
    c1.font = f_title
    c1.fill = navy
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 26

    ws.merge_cells("A2:T2")
    c2 = ws.cell(2, 1, f"Actualizado: {ahora_dt.strftime('%Y-%m-%d %H:%M ART')} • Tabla derecha (Q:T) con fórmulas dinámicas de TOTAL y % DE CERTEZA.")
    c2.font = f_sub
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    headers_esp = [
        "N°", "NOMBRE", "Base 0%", "$ Actual", "% subida", "Caz", "Comp",
        "BB 1H", "Autopsia (C→I→P)", "0. Etapa", "1. Caz-Tac (Reg/Fecha)",
        "2. Pre-Exp (SÍ/NO + Tray)", "3. Roja/Comp (Fecha)", "5. Pre-Gatillo (Detalle)",
        "6. Autopsia / Cazador (Detalle)"
    ]

    cur_r = 4
    for f_str in fechas_mes:
        dt = datetime.strptime(f_str, "%Y-%m-%d")
        items = sorted(dias_dict[f_str], key=lambda x: float(x.get("pct", 0) or 0), reverse=True)
        n_items = len(items)

        ws.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=15)
        b_dia = ws.cell(cur_r, 1, f"{dt.day} {MESES_ES[dt.month]} - {DIAS_SEMANA_ES[dt.weekday()]}  ({n_items} monedas)")
        b_dia.font = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
        b_dia.fill = slate_hdr
        b_dia.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[cur_r].height = 20

        ws.merge_cells(start_row=cur_r, start_column=17, end_row=cur_r, end_column=20)
        b_res = ws.cell(cur_r, 17, "RESUMEN DE CERTEZA DEL DÍA")
        b_res.font = Font(name="Arial", size=8.5, bold=True, color="FFFFFF")
        b_res.fill = teal
        b_res.alignment = Alignment(horizontal="center", vertical="center")

        hdr_r = cur_r + 1
        for ci, h in enumerate(headers_esp, 1):
            ch = ws.cell(hdr_r, ci, h)
            ch.font = f_th
            ch.fill = slate_hdr
            ch.border = bdr
            ch.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for ci_r, hr in enumerate(["CONCEPTO", "TOTAL", "ACIERTO", "% CERTEZA"], 17):
            chr_c = ws.cell(hdr_r, ci_r, hr)
            chr_c.font = f_th
            chr_c.fill = teal
            chr_c.border = bdr
            chr_c.alignment = Alignment(horizontal="center", vertical="center")

        data_start = hdr_r + 1
        for i_it, it in enumerate(items, 1):
            rr = data_start + i_it - 1
            mon = normalizar_simbolo(it.get("nombre", ""))
            base_v = float(it.get("base", 0) or 0)
            act_v = float(it.get("actual", 0) or 0)
            pct_dec = float(it.get("pct", 0) or 0) / 100.0

            r_list = radar_por_mon.get(mon, [])
            r_prev = [x for x in r_list if str(x.get("fecha_radar", ""))[:10] <= f_str]
            en_caz = bool(r_prev)
            f_rad_1 = min(str(x.get("fecha_radar", ""))[:10] for x in r_prev) if r_prev else ""
            roja_list = [
                x for x in r_prev
                if ("ROJO" in f"{x.get('estado','')} {x.get('categoria','')}".upper() or "COMP" in f"{x.get('estado','')} {x.get('categoria','')}".upper())
            ]
            en_comp = bool(roja_list)

            a_info = acache.get(f"{f_str}|{mon}", {})
            bb_txt = f"{a_info['bb_1h_pre']}%" if a_info.get("bb_1h_pre") is not None else "-"
            aut_cip = f"{a_info.get('hora_quiebre_5','-')} → {a_info.get('hora_quiebre_8','-')} → {a_info.get('hora_pico','-')}" if a_info else "—"
            aut_det = f"{a_info.get('hora_quiebre_5','-')} | {a_info.get('diagnostico','-')}" if a_info else "—"

            pg_info = pg_por_fecha_mon.get((f_str, mon))
            pg_txt = f"SÍ ({pg_info.get('estado_pase')})" if pg_info else "NO (sin gatillo 5m)"

            etapa_ok = "SÍ" if (en_caz or en_comp or bool(a_info)) else "NO"
            caz_txt = f"SÍ ({len(r_prev)}x) {f_rad_1}" if en_caz else "NO"
            pre_txt = f"SÍ ({f_rad_1})" if en_caz else "NO"
            roja_txt = f"SÍ ({min(str(x.get('fecha_radar',''))[:10] for x in roja_list)})" if en_comp else "NO"

            vals = [
                i_it, mon, base_v, act_v, pct_dec,
                1 if en_caz else 0, 1 if en_comp else 0,
                bb_txt, aut_cip, etapa_ok, caz_txt, pre_txt, roja_txt, pg_txt, aut_det
            ]
            for ci, v in enumerate(vals, 1):
                c = ws.cell(rr, ci, v)
                c.font = f_td
                c.border = bdr
                c.fill = ok_fill if (ci in (10, 11, 12, 13) and str(v).startswith("SÍ")) else white
                if ci in (3, 4):
                    c.number_format = "0.000000" if float(v or 0) < 0.01 else "0.0000"
                elif ci == 5:
                    c.number_format = "0.0%"
                if ci in (1, 6, 7, 8, 10):
                    c.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=(ci in (11, 12, 13, 14, 15)))

        data_end = data_start + n_items - 1
        conceptos = [
            ("1. Caz-Tac (SÍ)", f'=COUNTIF(K{data_start}:K{data_end},"SÍ*")'),
            ("Caz Espejo (=1)", f'=COUNTIF(F{data_start}:F{data_end},1)'),
            ("2. Pre-Exp (SÍ)", f'=COUNTIF(L{data_start}:L{data_end},"SÍ*")'),
            ("3. Rojo / Comp", f'=COUNTIF(M{data_start}:M{data_end},"SÍ*")'),
            ("5. Pre-Gatillo", f'=COUNTIF(N{data_start}:N{data_end},"SÍ*")'),
            ("No detectadas", f'=COUNTIF(K{data_start}:K{data_end},"NO*")'),
        ]
        for idx_c, (lbl, formula_ac) in enumerate(conceptos):
            rr_c = data_start + idx_c
            c_lbl = ws.cell(rr_c, 17, lbl)
            c_tot = ws.cell(rr_c, 18, f"=COUNTA(B{data_start}:B{data_end})")
            c_ac = ws.cell(rr_c, 19, formula_ac)
            c_pct = ws.cell(rr_c, 20, f"=IFERROR(S{rr_c}/R{rr_c},0)")
            for cc in (c_lbl, c_tot, c_ac, c_pct):
                cc.border = bdr
                cc.font = f_td_b if idx_c == 0 else f_td
                cc.fill = sub_fill if idx_c == 5 else white
            c_tot.alignment = Alignment(horizontal="center", vertical="center")
            c_ac.alignment = Alignment(horizontal="center", vertical="center")
            c_pct.alignment = Alignment(horizontal="center", vertical="center")
            c_pct.number_format = "0.0%"

        cur_r = data_end + 3

    widths = {
        1: 5, 2: 11, 3: 11, 4: 11, 5: 9, 6: 5, 7: 6, 8: 8, 9: 20,
        10: 8, 11: 20, 12: 18, 13: 20, 14: 20, 15: 42, 16: 3,
        17: 18, 18: 8, 19: 9, 20: 11
    }
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w


def actualizar_espejos_mensuales_dinamicos(
    wb: openpyxl.Workbook,
    dias_dict: dict,
    radar_hist: list,
    autopsia_cache: dict,
    log_entries: list,
    ahora_dt: datetime,
):
    """Genera/actualiza <MES> <AÑO>_ESPEJO para cada mes desde DICIEMBRE 2026 en adelante."""
    meses_presentes = {(ahora_dt.year, ahora_dt.month)}
    for f_str in dias_dict.keys():
        if re.match(r"^\d{4}-\d{2}-\d{2}$", f_str):
            dt_f = datetime.strptime(f_str, "%Y-%m-%d")
            if (dt_f.year, dt_f.month) >= (2026, 12):
                meses_presentes.add((dt_f.year, dt_f.month))

    for anio, mes in sorted(meses_presentes):
        dt_ref = ahora_dt.replace(year=anio, month=mes, day=1)
        actualizar_espejo_mensual(wb, dias_dict, radar_hist, autopsia_cache, log_entries, dt_ref)


def actualizar_autopsia_forense_desde_espejos(
    wb: openpyxl.Workbook,
    autopsia_cache: dict,
    ahora_dt: datetime,
):
    """Crea/actualiza AUTOPSIA_FORENSE_ESPEJO analizando completo desde DICIEMBRE 2026_ESPEJO en adelante."""
    sheet_name = "AUTOPSIA_FORENSE_ESPEJO"
    if sheet_name not in wb.sheetnames:
        ws = wb.create_sheet(title=sheet_name)
    else:
        ws = wb[sheet_name]

    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
    if ws.max_row > 0:
        ws.delete_rows(1, ws.max_row + 5)

    mes_a_num = {v: k for k, v in MESES_ES.items()}
    hojas_espejo = []
    for name in wb.sheetnames:
        m = re.match(r"^([A-ZÁÉÍÓÚÑ]+)\s+(\d{4})_ESPEJO$", name.strip().upper())
        if m and m.group(1) in mes_a_num:
            anio, mes = int(m.group(2)), mes_a_num[m.group(1)]
            if (anio, mes) >= (2026, 12):
                hojas_espejo.append(((anio, mes), name))
    hojas_espejo.sort(key=lambda x: x[0], reverse=True)

    acache = autopsia_cache if isinstance(autopsia_cache, dict) else {}
    filas_no_detectadas = []
    resumen_por_mes = {}

    for (anio, mes), h_name in hojas_espejo:
        ws_e = wb[h_name]
        cur_dia_num = None
        cur_fecha_str = ""
        tot_mes = si_mes = no_mes = alt_reales_no = 0

        for r in range(1, ws_e.max_row + 1):
            a_val = str(ws_e.cell(r, 1).value or "").strip()
            m_dia = re.match(r"^(\d{1,2})\s+([A-ZÁÉÍÓÚÑ]+)\s*-\s*[A-ZÁÉÍÓÚÑ]+", a_val.upper())
            if m_dia and m_dia.group(2) in mes_a_num:
                cur_dia_num = int(m_dia.group(1))
                cur_fecha_str = f"{anio}-{mes_a_num[m_dia.group(2)]:02d}-{cur_dia_num:02d}"
                continue

            mon_raw = ws_e.cell(r, 2).value
            if not mon_raw or str(mon_raw).strip().upper() == "NOMBRE":
                continue
            k_caz = str(ws_e.cell(r, 11).value or "").strip().upper()
            if not k_caz:
                continue

            tot_mes += 1
            if k_caz.startswith("SÍ") or k_caz.startswith("SI"):
                si_mes += 1
                continue

            no_mes += 1
            mon = normalizar_simbolo(mon_raw)
            cat_escape = clasificar_categoria_escape(mon)
            if cat_escape == "Altcoin Real — Filtro/Cupo":
                alt_reales_no += 1

            pct_sub = ws_e.cell(r, 5).value
            try:
                pct_num = float(pct_sub or 0)
            except (TypeError, ValueError):
                pct_num = 0.0
            bb_1h = ws_e.cell(r, 8).value
            pre_exp = str(ws_e.cell(r, 12).value or "NO").strip()
            roja_comp = str(ws_e.cell(r, 13).value or "NO").strip()
            pre_gat = str(ws_e.cell(r, 14).value or "NO").strip()
            aut_det = str(ws_e.cell(r, 15).value or "—").strip()

            a_info = acache.get(f"{cur_fecha_str}|{mon}", {})
            origen = "VIVO" if a_info else "RECONSTRUIDA_T0"
            hora_q5 = a_info.get("hora_quiebre_5", "-")
            vol_5m = a_info.get("vol_5m_mult_t0", "-")
            taker_t0 = a_info.get("taker_buy_t0", "-")
            diag = a_info.get("diagnostico", aut_det)

            filas_no_detectadas.append([
                h_name.replace("_ESPEJO", ""), cur_fecha_str, mon, cat_escape,
                pct_num, bb_1h or "-", hora_q5, vol_5m, taker_t0,
                pre_exp, roja_comp, pre_gat, origen, diag,
            ])

        resumen_por_mes[h_name.replace("_ESPEJO", "")] = (tot_mes, si_mes, no_mes, alt_reales_no)

    navy = PatternFill("solid", fgColor="0F172A")
    teal = PatternFill("solid", fgColor="0F766E")
    slate = PatternFill("solid", fgColor="1E3A5F")
    warn_fill = PatternFill("solid", fgColor="FEF3C7")
    red_fill = PatternFill("solid", fgColor="FEE2E2")
    thin = Side(border_style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:N1")
    c1 = ws.cell(1, 1, "AUTOPSIA FORENSE DESDE ESPEJOS (*_ESPEJO) • MONEDAS NO CAPTADAS POR EL SISTEMA (DESDE DIC 2026)")
    c1.font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    c1.fill = navy
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 24

    ws.merge_cells("A2:N2")
    c2 = ws.cell(2, 1, f"Actualizado: {ahora_dt.strftime('%Y-%m-%d %H:%M ART')} | Fuente: DICIEMBRE 2026_ESPEJO en adelante | Total escapes listados: {len(filas_no_detectadas)}")
    c2.font = Font(name="Arial", size=9, italic=True, color="475569")

    for ci, h in enumerate(["MES ESPEJO", "TOTAL MONEDAS", "CAPTADAS (SÍ)", "NO CAPTADAS (NO)", "% CAPTURA", "ALTCOINS REALES NO CAPTADAS"], 1):
        ch = ws.cell(4, ci, h)
        ch.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")
        ch.fill = teal
        ch.border = bdr
        ch.alignment = Alignment(horizontal="center", vertical="center")

    r_res = 5
    for m_lbl, (tot_m, si_m, no_m, alt_no) in resumen_por_mes.items():
        ws.cell(r_res, 1, m_lbl)
        ws.cell(r_res, 2, tot_m)
        ws.cell(r_res, 3, si_m)
        ws.cell(r_res, 4, no_m)
        ws.cell(r_res, 5, (si_m / tot_m) if tot_m > 0 else 0.0).number_format = "0.0%"
        ws.cell(r_res, 6, alt_no)
        for ci in range(1, 7):
            cc = ws.cell(r_res, ci)
            cc.border = bdr
            cc.font = Font(name="Arial", size=9, bold=(ci == 1))
            cc.alignment = Alignment(horizontal="left" if ci == 1 else "center", vertical="center")
        r_res += 1

    hdr_row = r_res + 2
    headers = [
        "MES", "FECHA", "MONEDA", "CATEGORÍA ESCAPE", "% SUBIDA", "BB 1H",
        "HORA +5% (ART)", "VOL 5M T0 (x)", "TAKER T0 %", "2. PRE-EXP",
        "3. ROJA/COMP", "5. PRE-GATILLO", "ORIGEN", "DIAGNÓSTICO AUTOPSIA"
    ]
    for ci, h in enumerate(headers, 1):
        ch = ws.cell(hdr_row, ci, h)
        ch.font = Font(name="Arial", size=9, bold=True, color="FFFFFF")
        ch.fill = slate
        ch.border = bdr
        ch.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, vals in enumerate(filas_no_detectadas, start=hdr_row + 1):
        for ci, v in enumerate(vals, 1):
            cc = ws.cell(idx, ci, v)
            cc.border = bdr
            cc.font = Font(name="Arial", size=8.5)
            if ci == 5:
                cc.number_format = "0.0%"
            if ci == 4:
                cc.fill = red_fill if v == "Altcoin Real — Filtro/Cupo" else warn_fill
            cc.alignment = Alignment(horizontal="left" if ci in (1, 3, 4, 14) else "center", vertical="center", wrap_text=(ci == 14))

    ws.freeze_panes = f"A{hdr_row + 1}"
    widths = {1: 15, 2: 12, 3: 13, 4: 24, 5: 10, 6: 9, 7: 13, 8: 12, 9: 11, 10: 12, 11: 12, 12: 14, 13: 16, 14: 48}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w


def ordenar_pestanas_libro(wb: openpyxl.Workbook):
    """Ordena: RESUMEN_EJECUTIVO -> meses cronológicos (con su _ESPEJO al lado) -> resto de hojas."""
    mes_a_num = {v: k for k, v in MESES_ES.items()}

    primera = []
    mensuales = []
    resto = []

    for name in wb.sheetnames:
        up = name.strip().upper()
        if up == "RESUMEN_EJECUTIVO":
            primera.append(name)
            continue

        m = re.match(r"^([A-ZÁÉÍÓÚÑ]+)\s+(\d{4})(_ESPEJO)?$", up)
        if m and m.group(1) in mes_a_num:
            anio = int(m.group(2))
            mes = mes_a_num[m.group(1)]
            es_espejo = 1 if m.group(3) else 0
            mensuales.append(((anio, mes, es_espejo), name))
        else:
            resto.append(name)

    mensuales.sort(key=lambda x: x[0])
    nuevo_orden = primera + [name for _, name in mensuales] + resto
    wb._sheets = [wb[name] for name in nuevo_orden]


def guardar_espejo_preexplosion(wb_origen: openpyxl.Workbook):
    if "VINETAS_HISTORIAL_GANADORAS" not in wb_origen.sheetnames:
        return
    wb_esp = openpyxl.Workbook()
    ws_src = wb_origen["VINETAS_HISTORIAL_GANADORAS"]
    ws_dst = wb_esp.active
    ws_dst.title = "VINETAS_HISTORIAL_GANADORAS"
    for r in range(1, ws_src.max_row + 1):
        for c in range(1, min(ws_src.max_column, 9) + 1):
            val = ws_src.cell(r, c).value
            if val is not None:
                ws_dst.cell(r, c, val)
    dir_xlsx = os.path.dirname(os.path.abspath(EXCEL_ESPEJO_PREEXP_FILE)) or "."
    fd, tmp_xlsx = tempfile.mkstemp(prefix=".tmp_", suffix=".xlsx", dir=dir_xlsx)
    os.close(fd)
    try:
        wb_esp.save(tmp_xlsx)
        os.replace(tmp_xlsx, EXCEL_ESPEJO_PREEXP_FILE)
    finally:
        wb_esp.close()


def actualizar_cruce_cazador_diario(wb: openpyxl.Workbook, dias_dict: dict, radar_hist: list, fecha_hoy_str: str):
    req_sheets = ["1_RESUMEN_DIARIO_OCT_DIC", "2_DETALLE_DIARIO_COMPLETO", "4_AUDITORIA_NO_DETECTADAS"]
    if any(s not in wb.sheetnames for s in req_sheets):
        return
    items_hoy = dias_dict.get(fecha_hoy_str, [])
    if not items_hoy:
        return

    fuente_radar = fusionar_y_deduplicar_radar([radar_hist or [], leer_detalle_operaciones_desde_wb(wb)])
    caz_por_mon = {}
    for r in fuente_radar:
        m = normalizar_simbolo(r.get("moneda") or "")
        f_r = str(r.get("fecha_radar") or "")[:10]
        if not m or not es_spot_puro(m) or not re.match(r"^\d{4}-\d{2}-\d{2}$", f_r):
            continue
        est = f"{r.get('estado') or ''} {r.get('categoria') or ''}".upper()
        info = caz_por_mon.setdefault(m, {"fechas": [], "roja_fechas": []})
        info["fechas"].append(f_r)
        if "ROJO" in est or "ROJA" in est:
            info["roja_fechas"].append(f_r)

    dt_hoy = datetime.strptime(fecha_hoy_str, "%Y-%m-%d")
    mes_txt = f"{dt_hoy.year}-{dt_hoy.month:02d}"
    dia_sem = DIAS_SEMANA_ES[dt_hoy.weekday()].capitalize()

    ws_det = wb["2_DETALLE_DIARIO_COMPLETO"]
    fechas_det_existentes = {str(ws_det.cell(rr, 1).value or "").strip()[:10] for rr in range(5, ws_det.max_row + 1) if ws_det.cell(rr, 1).value}

    detectadas_0_30 = rojas_0_30 = solo_verde_amar = no_detectadas = 0
    escapadas_reales = []
    nuevas_filas_det = []

    for idx, it in enumerate(sorted(items_hoy, key=lambda x: float(x.get("pct", 0) or 0), reverse=True), start=1):
        mon = normalizar_simbolo(it.get("nombre", ""))
        if not mon or not es_spot_puro(mon):
            continue
        pct_dec = float(it.get("pct", 0) or 0) / 100.0
        c_info = caz_por_mon.get(mon)

        en_caz, estado_dia, paso_roja = "❌ NO", "SIN AVISO", "➖ NO"
        reg_hist = len(c_info["fechas"]) if c_info else 0
        f_1ra = min(c_info["fechas"]) if (c_info and c_info["fechas"]) else "—"
        lag, diag, patron = "—", "ESCAPADA (<0d / Nunca)", "Revisar filtro/cupo"

        if c_info and c_info["fechas"]:
            fechas_validas = [
                (d_diff, fc) for fc in c_info["fechas"]
                if 0 <= (d_diff := (dt_hoy - datetime.strptime(fc, "%Y-%m-%d")).days) <= MEMORIA_HISTORICA_DIAS
            ]
            en_30 = [d for d, _ in fechas_validas if d <= 30]
            if en_30:
                en_caz = "✅ SÍ"
                detectadas_0_30 += 1
                lag = min(en_30)
                if any(0 <= (dt_hoy - datetime.strptime(fr, "%Y-%m-%d")).days <= 30 for fr in c_info["roja_fechas"]):
                    paso_roja, estado_dia = "✅ SÍ", "ROJA"
                    rojas_0_30 += 1
                    diag, patron = "CAPTURADA (ROJA)", "OK — En flujo"
                else:
                    estado_dia = "VERDE/AMARILLA"
                    solo_verde_amar += 1
                    diag, patron = "CAPTURADA (SOLO V/A)", "Carril rápido AMARILLO"
            elif fechas_validas:
                diag, patron = "RECURRENCIA >30D", "Memoria 45d"
                no_detectadas += 1
                escapadas_reales.append((mon, it, "Recurrencia >30d"))
            else:
                no_detectadas += 1
                escapadas_reales.append((mon, it, "Altcoin Real — Filtro/Cupo"))
        else:
            no_detectadas += 1
            escapadas_reales.append((mon, it, "Altcoin Real — Filtro/Cupo"))

        nuevas_filas_det.append([
            fecha_hoy_str, mes_txt, idx, mon, pct_dec, en_caz, estado_dia,
            paso_roja, reg_hist, f_1ra, lag, en_caz, diag,
            "DETECTADA" if en_caz == "✅ SÍ" else "Altcoin Real — Filtro/Cupo",
            patron, "BOT_GANADORAS_DIARIO",
        ])

    if fecha_hoy_str not in fechas_det_existentes and nuevas_filas_det:
        ws_det.insert_rows(5, amount=len(nuevas_filas_det))
        for i_row, vals in enumerate(nuevas_filas_det, start=5):
            for c_i, val in enumerate(vals, start=1):
                cell = ws_det.cell(i_row, c_i, val)
                if c_i == 5:
                    cell.number_format = "0.00%"

    ws_res = wb["1_RESUMEN_DIARIO_OCT_DIC"]
    fechas_res_existentes = {str(ws_res.cell(rr, 1).value or "").strip()[:10] for rr in range(5, ws_res.max_row + 1) if ws_res.cell(rr, 1).value}
    total_hoy = detectadas_0_30 + no_detectadas
    if fecha_hoy_str not in fechas_res_existentes and total_hoy > 0:
        ws_res.insert_rows(5, amount=1)
        obs = "100% capturado en Cazador" if no_detectadas == 0 else f"{no_detectadas} alt(s) real(es) escapada(s)"
        fila_res = [
            fecha_hoy_str, mes_txt, dia_sem, total_hoy, detectadas_0_30, detectadas_0_30 / total_hoy,
            rojas_0_30, rojas_0_30 / total_hoy, solo_verde_amar, no_detectadas, no_detectadas,
            0, 0, 0, obs,
        ]
        for c_i, val in enumerate(fila_res, start=1):
            cell = ws_res.cell(5, c_i, val)
            if c_i in (6, 8):
                cell.number_format = "0.0%"

    ws_nd = wb["4_AUDITORIA_NO_DETECTADAS"]
    if fecha_hoy_str not in fechas_det_existentes and escapadas_reales:
        mapa_nd = {normalizar_simbolo(ws_nd.cell(rr, 1).value): rr for rr in range(5, ws_nd.max_row + 1) if ws_nd.cell(rr, 1).value}
        for mon, it, cat_esc in escapadas_reales:
            pct_dec = float(it.get("pct", 0) or 0) / 100.0
            base_v, act_v = float(it.get("base", 0) or 0), float(it.get("actual", 0) or 0)
            if mon in mapa_nd:
                rr_ex = mapa_nd[mon]
                ws_nd.cell(rr_ex, 3, int(ws_nd.cell(rr_ex, 3).value or 0) + 1)
                ws_nd.cell(rr_ex, 5, fecha_hoy_str)
                if pct_dec > float(ws_nd.cell(rr_ex, 6).value or 0):
                    ws_nd.cell(rr_ex, 6, pct_dec)
                    ws_nd.cell(rr_ex, 7, base_v)
                    ws_nd.cell(rr_ex, 8, act_v)
            else:
                new_r = ws_nd.max_row + 1
                for c_i, v in enumerate([mon, cat_esc, 1, fecha_hoy_str, fecha_hoy_str, pct_dec, base_v, act_v, "—", 0, "Revisar MAX_VERDES_DIA / cambio +16%"], 1):
                    cell = ws_nd.cell(new_r, c_i, v)
                    if c_i == 6:
                        cell.number_format = "0.00%"


def actualizar_resumen_ejecutivo(wb: openpyxl.Workbook, dias_dict: dict, radar_hist: list, autopsia_cache: dict, ahora_dt: datetime):
    ws = wb["RESUMEN_EJECUTIVO"]
    ws.views.sheetView[0].showGridLines = True

    thin = Side(border_style="thin", color="CBD5E1")
    med = Side(border_style="medium", color="0F172A")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)
    bdr_top = Border(left=thin, right=thin, top=med, bottom=thin)

    navy = PatternFill("solid", fgColor="0F172A")
    teal = PatternFill("solid", fgColor="0F766E")
    slate_hdr = PatternFill("solid", fgColor="1E3A5F")
    sub_fill = PatternFill("solid", fgColor="F1F5F9")
    ok_fill = PatternFill("solid", fgColor="DCFCE7")
    warn_fill = PatternFill("solid", fgColor="FEF3C7")
    no_fill = PatternFill("solid", fgColor="FEE2E2")
    white = PatternFill("solid", fgColor="FFFFFF")

    font_title = Font(name="Arial", size=12, bold=True, color="FFFFFF")
    font_sub = Font(name="Arial", size=9, italic=True, color="475569")
    font_sec = Font(name="Arial", size=10, bold=True, color="0F172A")
    font_th = Font(name="Arial", size=9, bold=True, color="FFFFFF")
    font_td = Font(name="Arial", size=9, color="0F172A")
    font_td_b = Font(name="Arial", size=9, bold=True, color="0F172A")

    ws.delete_rows(1, ws.max_row + 10)
    for ch in list(ws._charts):
        ws._charts.remove(ch)

    ws.merge_cells("A1:K1")
    c1 = ws.cell(1, 1, f"RESUMEN EJECUTIVO • {MESES_ES[ahora_dt.month]} {ahora_dt.year} (GANADORAS, PROCESO Y EFECTIVIDAD)")
    c1.font = font_title
    c1.fill = navy
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:K2")
    c2 = ws.cell(2, 1, f"Actualizado: {ahora_dt.strftime('%Y-%m-%d %H:%M ART')} • Resumen mensual directo de monedas ganadoras, embudo y efectividad.")
    c2.font = font_sub
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 18

    meses_data = {}
    for f_str, lista in sorted(dias_dict.items()):
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", f_str):
            continue
        dt = datetime.strptime(f_str, "%Y-%m-%d")
        m_key = f"{MESES_ES[dt.month]} {dt.year}"
        meses_data.setdefault(m_key, {})[f_str] = lista

    mes_actual_key = f"{MESES_ES[ahora_dt.month]} {ahora_dt.year}"
    if mes_actual_key not in meses_data and meses_data:
        mes_actual_key = sorted(meses_data.keys())[-1]
    dias_mes = meses_data.get(mes_actual_key, {})

    radar_por_mon = {}
    for r in (radar_hist or []):
        m = normalizar_simbolo(r.get("moneda") or "")
        if m:
            radar_por_mon.setdefault(m, []).append(r)

    unicas_mes = len({normalizar_simbolo(it.get("nombre", "")) for v in dias_mes.values() for it in v if normalizar_simbolo(it.get("nombre", ""))})
    auto_ok = 0

    filas_diarias = []
    for f_str in sorted(dias_mes.keys()):
        lista = dias_mes[f_str]
        dt = datetime.strptime(f_str, "%Y-%m-%d")
        tot_d = len(lista)
        d_caz = d_pre = d_comp = d_pg = 0
        for it in lista:
            m = normalizar_simbolo(it.get("nombre", ""))
            if not m:
                continue
            r_list = radar_por_mon.get(m, [])
            en_caz = any(str(x.get("fecha_radar", ""))[:10] <= f_str for x in r_list)
            en_comp = any(("ROJO" in f"{x.get('estado','')} {x.get('categoria','')}".upper() or "COMP" in f"{x.get('estado','')} {x.get('categoria','')}".upper()) for x in r_list)
            en_auto = f"{f_str}|{m}" in (autopsia_cache or {})
            if en_caz:
                d_caz += 1
                d_pre += 1
            if en_comp:
                d_comp += 1
            if en_auto:
                auto_ok += 1
                if (autopsia_cache.get(f"{f_str}|{m}", {}).get("vol_5m_mult_t0") or 0) >= PREGATILLO_VOL_5M_MIN:
                    d_pg += 1
        filas_diarias.append((f_str, DIAS_SEMANA_ES[dt.weekday()], tot_d, d_caz, d_pre, d_comp, d_pg))

    d_start = 18
    h_row = d_start + 1
    t_row = h_row + 1 + len(filas_diarias)

    ws.merge_cells("A4:E4")
    s1 = ws.cell(4, 1, f"1. RESUMEN MENSUAL — {mes_actual_key}")
    s1.font = font_sec
    s1.fill = sub_fill
    s1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[4].height = 22

    for i, h in enumerate(["Métrica / Etapa del Proceso", "Valor", "% s/ Total", "Estado", "Lectura rápida"]):
        cell = ws.cell(5, 1 + i, h)
        cell.font = font_th
        cell.fill = slate_hdr
        cell.alignment = Alignment(horizontal="center" if i in (1, 2, 3) else "left", vertical="center", indent=0 if i in (1, 2, 3) else 1)
        cell.border = bdr
    ws.row_dimensions[5].height = 24

    res_rows = [
        ("Total registros ganadoras", f"=C{t_row}", "BASE", f"{len(dias_mes)} días auditados"),
        ("Monedas únicas ganadoras", unicas_mes, "INFO", "Tickers distintos en el mes"),
        ("1. Caz-Tac (con respaldo)", f"=D{t_row}", "OK", "Detección temprana"),
        ("2. Pre-Explosión (flujo)", f"=F{t_row}", "OK", "Anticipación previa"),
        ("3. Rojo / Compresión", f"=H{t_row}", "MED", "Pasan a caja / seguimiento"),
        ("5. Pre-Gatillo 5m (calibrado)", f"=J{t_row}", "CRIT", "Log append-only activo"),
        ("6. Autopsia / Cazador (con dato)", auto_ok, "OK", "Trazabilidad 5m/1H"),
    ]
    for idx_r, (lbl, val, est, note) in enumerate(res_rows):
        rr = 6 + idx_r
        ws.row_dimensions[rr].height = 20
        c_lbl = ws.cell(rr, 1, lbl)
        c_val = ws.cell(rr, 2, val)
        c_pct = ws.cell(rr, 3, f"=IFERROR(B{rr}/$B$6,0)" if idx_r > 0 else 1.0)
        c_est = ws.cell(rr, 4, est)
        c_not = ws.cell(rr, 5, note)
        for cc in (c_lbl, c_val, c_pct, c_est, c_not):
            cc.border = bdr
            cc.font = font_td_b if idx_r in (0, 2, 5) else font_td
            cc.fill = white
        c_lbl.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.number_format = "#,##0"
        c_pct.alignment = Alignment(horizontal="center", vertical="center")
        c_pct.number_format = "0.0%"
        c_est.alignment = Alignment(horizontal="center", vertical="center")
        c_not.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        c_est.fill = ok_fill if est == "OK" else (warn_fill if est == "MED" else (no_fill if est == "CRIT" else sub_fill))

    ws.merge_cells("G4:K4")
    s2 = ws.cell(4, 7, "2. COMPARATIVA MENSUAL")
    s2.font = font_sec
    s2.fill = sub_fill
    s2.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    for i, h in enumerate(["Mes", "Días", "Registros", "Únicas", "Prom. %"]):
        cell = ws.cell(5, 7 + i, h)
        cell.font = font_th
        cell.fill = teal
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = bdr

    for i_m, m_key in enumerate(sorted(meses_data.keys(), reverse=True)[:4]):
        rr = 6 + i_m
        d_m = meses_data[m_key]
        regs_m = [it for v in d_m.values() for it in v]
        pcts_m = [float(it.get("pct", 0) or 0) / 100.0 for it in regs_m]
        uniq_m = len({normalizar_simbolo(it.get("nombre", "")) for it in regs_m if normalizar_simbolo(it.get("nombre", ""))})
        vals = [m_key, len(d_m), len(regs_m), uniq_m, statistics.mean(pcts_m) if pcts_m else 0.0]
        for i_v, v in enumerate(vals):
            cell = ws.cell(rr, 7 + i_v, v)
            cell.border = bdr
            cell.font = font_td_b if m_key == mes_actual_key else font_td
            cell.fill = sub_fill if m_key == mes_actual_key else white
            cell.alignment = Alignment(horizontal="left" if i_v == 0 else "center", vertical="center")
            if i_v in (1, 2, 3):
                cell.number_format = "#,##0"
            elif i_v == 4:
                cell.number_format = "0.0%"

    ws.merge_cells(start_row=d_start, start_column=1, end_row=d_start, end_column=11)
    s3 = ws.cell(d_start, 1, f"3. EFECTIVIDAD DIARIA — {mes_actual_key}")
    s3.font = font_sec
    s3.fill = sub_fill
    s3.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[d_start].height = 22

    hdrs_3 = [
        "Fecha", "Día", "Total", "Caz-Tac", "% Caz-Tac",
        "Pre-Exp", "% Pre-Exp", "Rojo/Comp", "% Rojo/Comp",
        "Pre-Gatillo", "% Pre-Gatillo"
    ]
    for i, h in enumerate(hdrs_3):
        cell = ws.cell(h_row, 1 + i, h)
        cell.font = font_th
        cell.fill = slate_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = bdr
    ws.row_dimensions[h_row].height = 24

    for i_f, (f_str, d_nom, tot_d, d_caz, d_pre, d_comp, d_pg) in enumerate(filas_diarias):
        rr = h_row + 1 + i_f
        ws.row_dimensions[rr].height = 19
        ws.cell(rr, 1, f_str)
        ws.cell(rr, 2, d_nom)
        ws.cell(rr, 3, tot_d)
        ws.cell(rr, 4, d_caz)
        ws.cell(rr, 5, f"=IFERROR(D{rr}/C{rr},0)")
        ws.cell(rr, 6, d_pre)
        ws.cell(rr, 7, f"=IFERROR(F{rr}/C{rr},0)")
        ws.cell(rr, 8, d_comp)
        ws.cell(rr, 9, f"=IFERROR(H{rr}/C{rr},0)")
        ws.cell(rr, 10, d_pg)
        ws.cell(rr, 11, f"=IFERROR(J{rr}/C{rr},0)")
        for ci_c in range(1, 12):
            cc = ws.cell(rr, ci_c)
            cc.border = bdr
            cc.font = font_td
            cc.fill = white
            cc.alignment = Alignment(horizontal="left" if ci_c == 2 else "center", vertical="center")
            if ci_c in (3, 4, 6, 8, 10):
                cc.number_format = "#,##0"
            elif ci_c in (5, 7, 9, 11):
                cc.number_format = "0.0%"

    ws.row_dimensions[t_row].height = 22
    ws.cell(t_row, 1, "TOTAL MES")
    ws.cell(t_row, 2, f"{len(filas_diarias)} DÍAS")
    for col_i, col_l in [(3, "C"), (4, "D"), (6, "F"), (8, "H"), (10, "J")]:
        ws.cell(t_row, col_i, f"=SUM({col_l}{h_row+1}:{col_l}{t_row-1})")
    ws.cell(t_row, 5, f"=IFERROR(D{t_row}/C{t_row},0)")
    ws.cell(t_row, 7, f"=IFERROR(F{t_row}/C{t_row},0)")
    ws.cell(t_row, 9, f"=IFERROR(H{t_row}/C{t_row},0)")
    ws.cell(t_row, 11, f"=IFERROR(J{t_row}/C{t_row},0)")
    for ci_c in range(1, 12):
        cc = ws.cell(t_row, ci_c)
        cc.border = bdr_top
        cc.font = font_td_b
        cc.fill = sub_fill
        cc.alignment = Alignment(horizontal="left" if ci_c == 2 else "center", vertical="center")
        if ci_c in (3, 4, 6, 8, 10):
            cc.number_format = "#,##0"
        elif ci_c in (5, 7, 9, 11):
            cc.number_format = "0.0%"

    if len(filas_diarias) > 0:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "Efectividad Diaria: Caz-Tac vs Pre-Gatillo"
        chart.y_axis.title = "% del día"
        chart.x_axis.title = "Fecha"
        chart.add_data(Reference(ws, min_col=5, min_row=h_row, max_row=t_row - 1), titles_from_data=True)
        chart.add_data(Reference(ws, min_col=11, min_row=h_row, max_row=t_row - 1), titles_from_data=True)
        chart.set_categories(Reference(ws, min_col=1, min_row=h_row + 1, max_row=t_row - 1))
        chart.width = 18
        chart.height = 10
        ws.add_chart(chart, "G11")

    widths = {1: 30, 2: 12, 3: 12, 4: 12, 5: 28, 6: 12, 7: 18, 8: 13, 9: 14, 10: 13, 11: 14}
    for ci, w in widths.items():
        ws.column_dimensions[get_column_letter(ci)].width = w


def registrar_pre_gatillo_append_only(radar_hist: list, autopsia_cache: dict, fecha_corte_str: str) -> list:
    log_previo = cargar_json(PREGATILLO_LOG_FILE, [])
    if not isinstance(log_previo, list):
        log_previo = []

    mapa = {}
    for entry in log_previo:
        if not isinstance(entry, dict):
            continue
        k = (str(entry.get("fecha_corte", ""))[:10], normalizar_simbolo(entry.get("moneda", "")))
        if k[0] and k[1]:
            mapa[k] = dict(entry)

    acache = autopsia_cache if isinstance(autopsia_cache, dict) else {}
    for r in (radar_hist or []):
        mon = normalizar_simbolo(r.get("moneda") or "")
        if not mon or not es_spot_puro(mon):
            continue
        est_raw = f"{r.get('estado','')} {r.get('categoria','')}".upper()
        if not ("ROJO" in est_raw or "ROJA" in est_raw or "COMP" in est_raw):
            continue

        ruta_col = str(r.get("categoria") or r.get("estado") or "🟢->🔴")
        recorrido = calcular_recorrido_desde_ruta(ruta_col)
        a_info = acache.get(f"{fecha_corte_str}|{mon}", {})

        bb_1h = a_info.get("bb_1h_pre")
        taker_pct = a_info.get("taker_buy_t0")
        vol_t0 = a_info.get("vol_5m_mult_t0")
        rsi_1h = a_info.get("rsi_1h_pre")
        macd_pos = bool(a_info.get("cruce_ma", "").startswith("ALCISTA"))

        key = (fecha_corte_str, mon)
        prev = mapa.get(key, {})
        vol_max = max(float(prev.get("vol_5m_max") or 0.0), float(vol_t0 or 0.0))
        taker_max = max(float(prev.get("taker_buy_max") or 0.0), float(taker_pct or 0.0))

        estado_pase, score = evaluar_estado_pre_gatillo(
            bb_1h_pct=float(bb_1h) if bb_1h is not None else None,
            taker_buy_pct=float(taker_max) if taker_max > 0 else None,
            vol_5m_max=vol_max if vol_max > 0 else None,
            rsi_1h=float(rsi_1h) if rsi_1h is not None else None,
            macd_positivo=macd_pos,
        )

        mapa[key] = {
            "fecha_corte": fecha_corte_str,
            "moneda": mon,
            "ruta_colores": ruta_col,
            "recorrido": recorrido,
            "precio_ref": float(r.get("precio_radar") or prev.get("precio_ref") or 0.0),
            "bb_1h_pct": bb_1h if bb_1h is not None else prev.get("bb_1h_pct"),
            "taker_buy_max": taker_max if taker_max > 0 else prev.get("taker_buy_max"),
            "vol_5m_max": vol_max if vol_max > 0 else prev.get("vol_5m_max"),
            "rsi_1h": rsi_1h if rsi_1h is not None else prev.get("rsi_1h"),
            "score": score,
            "estado_pase": estado_pase,
        }

    log_ordenado = sorted(mapa.values(), key=lambda x: (x["fecha_corte"], -int(x.get("score", 0)), x["moneda"]))
    if len(log_ordenado) >= len(log_previo):
        guardar_json(PREGATILLO_LOG_FILE, log_ordenado, hacer_backup=True)
        return log_ordenado
    return log_previo


def actualizar_hoja_pre_gatillo_log(wb: openpyxl.Workbook, log_entries: list, ahora_dt: datetime):
    ws = wb["PRE_GATILLO_LOG"]
    ws.delete_rows(1, ws.max_row + 5)
    ws.cell(1, 1, "PRE-GATILLO 5M • LOG ACUMULATIVO (APPEND-ONLY) + REGLA UNIFICADA").font = Font(name="Arial", size=11, bold=True)
    ws.cell(2, 1, f"Actualizado: {ahora_dt.strftime('%Y-%m-%d %H:%M:%S')} ART | Registros históricos: {len(log_entries)}")
    headers = [
        "FECHA_CORTE", "MONEDA", "RECORRIDO", "PRECIO_REF", "BB_1H_%",
        "TAKER_BUY_MAX_%", "VOL_5M_MAX_X", "RSI_1H", "SCORE", "ESTADO_PASE"
    ]
    for c_i, h in enumerate(headers, 1):
        ws.cell(4, c_i, h).font = Font(name="Arial", size=9, bold=True)
    for idx, e in enumerate(reversed(log_entries), start=5):
        vals = [
            e.get("fecha_corte"), e.get("moneda"), e.get("recorrido"), e.get("precio_ref"),
            e.get("bb_1h_pct"), e.get("taker_buy_max"), e.get("vol_5m_max"),
            e.get("rsi_1h"), e.get("score"), e.get("estado_pase"),
        ]
        for c_i, v in enumerate(vals, 1):
            ws.cell(idx, c_i, v)


def generar_excel_auditoria(datos_hoy: list = None, fecha_hoy_str: str = None) -> tuple:
    ahora_dt = ahora_art()
    if not fecha_hoy_str:
        fecha_hoy_str = ahora_dt.strftime("%Y-%m-%d")

    wb = cargar_o_inicializar_workbook()
    asegurar_hojas_unificadas(wb)

    historial_raw = cargar_json(HISTORIAL_GANADORAS_FILE, {})
    historial_dias = extraer_dias_desde_historial_ganadoras(historial_raw)
    dias_excel = extraer_dias_desde_hojas_mensuales(wb)

    dias_combinados = dict(dias_excel)
    for f_str, lista in historial_dias.items():
        validos = [it for it in lista if isinstance(it, dict) and es_spot_puro(normalizar_simbolo(it.get("nombre") or it.get("simbolo") or ""))]
        if validos and (f_str not in dias_combinados or len(validos) > len(dias_combinados[f_str])):
            dias_combinados[f_str] = validos

    # Limpia el registro fantasma de ENERO 2026 generado por el cruce de año anterior
    removed_ghost = dias_combinados.pop("2026-01-01", None) is not None

    dias_combinados, n_purgadas = purgar_congeladas_historico(dias_combinados, min_reps=3)
    hubo_cambios_json = (n_purgadas > 0) or removed_ghost

    if datos_hoy:
        limpios = []
        for item in datos_hoy:
            nom = normalizar_simbolo(item.get("simbolo") or item.get("nombre") or "")
            if not nom or not es_spot_puro(nom):
                continue
            pct_v = float(item.get("pct_24h") if item.get("pct_24h") is not None else item.get("pct", 0))
            act_v = float(item.get("precio") if item.get("precio") is not None else item.get("actual", 0))
            base_v = float(item.get("base") or (act_v / (1.0 + pct_v / 100.0) if (1.0 + pct_v / 100.0) != 0 else act_v))
            limpios.append({"nombre": nom, "base": base_v, "actual": act_v, "pct": round(pct_v, 4)})
        limpios = filtrar_congeladas(limpios, dias_combinados, fecha_hoy_str)
        if limpios:
            limpios.sort(key=lambda x: x["pct"], reverse=True)
            dias_combinados[fecha_hoy_str] = limpios[:20]
            hubo_cambios_json = True

    if hubo_cambios_json or not isinstance(historial_raw, dict) or not historial_raw.get("ts_epoch") or not historial_raw.get("id_ciclo"):
        guardar_historial_ganadoras_sincronizado(dias_combinados, hacer_backup=hubo_cambios_json)

    poblar_hojas_mensuales_dinamicas(wb, dias_combinados, ahora_dt)

    radar_hist = fusionar_y_deduplicar_radar([leer_detalle_operaciones_desde_wb(wb), cargar_semilla_backup_excel()])
    radar_hist = sincronizar_radar_con_pre_explosion(radar_hist)

    recalcular_hojas_analiticas(wb, dias_combinados, radar_hist, ahora_dt)
    autopsia_cache = actualizar_autopsia_viva(wb, datos_hoy, fecha_hoy_str)
    actualizar_vinetas_continuas(wb, dias_combinados, radar_hist, autopsia_cache)
    actualizar_cruce_cazador_diario(wb, dias_combinados, radar_hist, fecha_hoy_str)

    log_entries = registrar_pre_gatillo_append_only(radar_hist, autopsia_cache, fecha_hoy_str)
    actualizar_hoja_pre_gatillo_log(wb, log_entries, ahora_dt)
    actualizar_espejos_mensuales_dinamicos(wb, dias_combinados, radar_hist, autopsia_cache, log_entries, ahora_dt)
    actualizar_autopsia_forense_desde_espejos(wb, autopsia_cache, ahora_dt)
    actualizar_resumen_ejecutivo(wb, dias_combinados, radar_hist, autopsia_cache, ahora_dt)
    ordenar_pestanas_libro(wb)

    if os.path.exists(EXCEL_UNIFICADO_FILE):
        crear_backup_archivo(EXCEL_UNIFICADO_FILE)

    dir_xlsx = os.path.dirname(os.path.abspath(EXCEL_UNIFICADO_FILE)) or "."
    fd, tmp_xlsx = tempfile.mkstemp(prefix=".tmp_", suffix=".xlsx", dir=dir_xlsx)
    os.close(fd)
    try:
        wb.save(tmp_xlsx)
        os.replace(tmp_xlsx, EXCEL_UNIFICADO_FILE)
    finally:
        if os.path.exists(tmp_xlsx):
            os.remove(tmp_xlsx)

    # Mantiene sincronizado el nombre legacy para compatibilidad con workflows existentes
    try:
        shutil.copy2(EXCEL_UNIFICADO_FILE, EXCEL_UNIFICADO_LEGACY_SPACE)
    except Exception as e:
        print(f"[WARN] No se pudo actualizar espejo legacy {EXCEL_UNIFICADO_LEGACY_SPACE}: {e}")

    guardar_espejo_preexplosion(wb)

    conteo_spot = {}
    for lista in dias_combinados.values():
        for it in lista:
            m = normalizar_simbolo(it.get("nombre", ""))
            if m and es_spot_puro(m):
                conteo_spot[m] = conteo_spot.get(m, 0) + 1
    lideres_spot = [k for k, v in sorted(conteo_spot.items(), key=lambda x: (-x[1], x[0])) if v >= 2][:6]

    ws_param = wb["PARAMETROS_RADAR"]
    aciertos_txt = "0"
    prom_txt = med_txt = p75_txt = "0.0 días"
    for r in range(5, ws_param.max_row + 1):
        lbl = str(ws_param.cell(r, 1).value or "")
        val = str(ws_param.cell(r, 2).value or "").strip()
        if "Aciertos Confirmados" in lbl and val:
            aciertos_txt = val
        elif "TIEMPO PROMEDIO DE DEMORA" in lbl and val:
            prom_txt = val.replace(" días", "d")
        elif "MEDIANA DE DEMORA" in lbl and val:
            med_txt = val.replace(" días", "d")
        elif "PERCENTIL 75 DE DEMORA" in lbl and val:
            p75_txt = val.replace(" días", "d")

    return EXCEL_UNIFICADO_FILE, {
        "dias_auditados": len(dias_combinados),
        "lideres_spot": lideres_spot,
        "aciertos": aciertos_txt,
        "demora": f"prom {prom_txt} / mediana {med_txt} / P75 {p75_txt}",
    }


def generar_grafico_top10(datos_hoy: list, hora_art_str: str) -> str:
    top10 = datos_hoy[:10] if datos_hoy else []
    if not top10:
        return ""
    labels = [normalizar_simbolo(x.get("simbolo") or x.get("nombre")) for x in top10][::-1]
    pcts = [float(x.get("pct_24h") if x.get("pct_24h") is not None else x.get("pct", 0)) for x in top10][::-1]

    bg_color = "#061321"
    plt.rcParams["font.sans-serif"] = "DejaVu Sans"
    fig, ax = plt.subplots(figsize=(7.2, 6.2), dpi=160)
    fig.patch.set_facecolor(bg_color)
    ax.set_facecolor(bg_color)

    barras = ax.barh(range(len(labels)), pcts, height=0.52, color="#00d26a")
    ax.set_yticks(range(len(labels)))
    ax.set_yticklabels(labels, color="#58a6ff", fontsize=9.5, fontweight="bold")
    ax.tick_params(axis="x", colors="#9fb3c8", labelsize=8.5)
    ax.set_xlim(0, max(30.0, (max(pcts) if pcts else 10.0) * 1.18))
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    for sp in ("left", "bottom"):
        ax.spines[sp].set_color("#274059")
    ax.xaxis.grid(True, linestyle="--", alpha=0.22, color="#6c8aa6")
    ax.set_axisbelow(True)

    for bar, val in zip(barras, pcts):
        ax.text(val + ax.get_xlim()[1] * 0.015, bar.get_y() + bar.get_height() / 2.0, f"+{val:.1f}%", va="center", color="#ffffff", fontsize=9.5, fontweight="bold")

    ax.text(0.0, 1.08, "TOP 10 MONEDAS GANADORAS (24H) • ESPEJO BINANCE SPOT", transform=ax.transAxes, color="#39e58c", fontsize=10.5, fontweight="bold")
    ax.text(0.0, 1.03, f"Lectura en vivo: {hora_art_str} | Spot USDT Activo", transform=ax.transAxes, color="#9fb3c8", fontsize=8.2)
    plt.subplots_adjust(left=0.14, right=0.95, top=0.86, bottom=0.10)
    plt.savefig(DASHBOARD_GANADORAS_IMG, facecolor=bg_color)
    plt.close(fig)
    return DASHBOARD_GANADORAS_IMG


def enviar_telegram_mensaje(texto: str, topic_id: str = "", max_retries: int = 3):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    payload = {"chat_id": TELEGRAM_CHAT_ID, "text": texto[:4000], "parse_mode": "HTML", "disable_web_page_preview": True}
    if topic_id:
        try:
            payload["message_thread_id"] = int(topic_id)
        except Exception:
            pass
    for _ in range(max_retries):
        try:
            r = requests.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage", json=payload, timeout=15)
            if r.status_code != 429:
                return
            time.sleep(int(r.json().get("parameters", {}).get("retry_after", 5)) + 1)
        except Exception:
            time.sleep(3)


def enviar_telegram_foto(ruta_imagen: str, caption: str = "", topic_id: str = "", max_retries: int = 3):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not ruta_imagen or not os.path.exists(ruta_imagen):
        return
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000]}
    if topic_id:
        try:
            data["message_thread_id"] = int(topic_id)
        except Exception:
            pass
    for _ in range(max_retries):
        try:
            with open(ruta_imagen, "rb") as f:
                r = requests.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto", data=data, files={"photo": f}, timeout=25)
            if r.status_code != 429:
                return
            time.sleep(int(r.json().get("parameters", {}).get("retry_after", 5)) + 1)
        except Exception:
            time.sleep(3)


def enviar_telegram_documento(ruta_archivo: str, caption: str = "", topic_id: str = "", max_retries: int = 3):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(ruta_archivo):
        return
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000]}
    if topic_id:
        try:
            data["message_thread_id"] = int(topic_id)
        except Exception:
            pass
    for _ in range(max_retries):
        try:
            with open(ruta_archivo, "rb") as f:
                r = requests.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument", data=data, files={"document": f}, timeout=30)
            if r.status_code != 429:
                return
            time.sleep(int(r.json().get("parameters", {}).get("retry_after", 5)) + 1)
        except Exception:
            time.sleep(3)


def ejecutar_etapa_3_auditoria_verde(datos_hoy: list = None, fecha_hoy_str: str = None) -> str:
    ruta, _ = generar_excel_auditoria(datos_hoy=datos_hoy, fecha_hoy_str=fecha_hoy_str)
    return ruta


def main():
    ahora_dt = ahora_art()
    fecha_hoy_str = ahora_dt.strftime("%Y-%m-%d")
    hora_art_str = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    hora_corta_art = ahora_dt.strftime("%Y-%m-%d %H:%M ART")

    datos_hoy = []
    try:
        tickers = obtener_tickers_binance()
        ganadoras = [
            v for v in tickers.values()
            if es_spot_puro(v["simbolo"]) and v["pct_24h"] >= UMBRAL_GANADORA_PCT and v["volumen_usdt"] >= 100_000
        ]
        ganadoras.sort(key=lambda x: x["pct_24h"], reverse=True)
        datos_hoy = ganadoras[:20]
    except Exception as e:
        print(f"[WARN] No se pudieron consultar tickers en vivo ({e}).")

    ruta_excel, resumen_meta = generar_excel_auditoria(datos_hoy=datos_hoy, fecha_hoy_str=fecha_hoy_str)
    topic_destino = TOPIC_ID_GANADORAS or TOPIC_ID_CENTRAL

    debe_enviar_excel = (
        ENVIAR_EXCEL_SIEMPRE in ("1", "true", "yes", "si")
        or (ahora_dt.weekday() == 6)
        or (FORZAR_SEMANAL in ("1", "true", "yes", "si"))
    )
    if debe_enviar_excel and os.path.exists(ruta_excel):
        enviar_telegram_documento(
            ruta_excel,
            caption=f"Planilla Unificada Actualizada ({hora_corta_art}): {EXCEL_UNIFICADO_FILE}",
            topic_id=topic_destino,
        )

    if datos_hoy:
        img_path = generar_grafico_top10(datos_hoy, hora_art_str)
        if img_path and os.path.exists(img_path):
            enviar_telegram_foto(img_path, topic_id=topic_destino)

        lideres_str = ", ".join(resumen_meta.get("lideres_spot", []))
        enviar_telegram_mensaje(
            f"🏆 <b>ETAPA 3 • MONEDAS GANADORAS (24H)</b>\n📅 {hora_art_str}\n"
            f"📊 Base acumulada: {resumen_meta.get('dias_auditados', 0)} días\n"
            f"🔁 <b>Líderes reincidentes:</b> {lideres_str}\n"
            f"🎯 Conversión Radar->Ganadora: {resumen_meta.get('aciertos', '0')} ({resumen_meta.get('demora', '')})",
            topic_id=topic_destino,
        )
        medallas = {1: "🥇", 2: "🥈", 3: "🥉"}
        for idx, item in enumerate(datos_hoy[:10], 1):
            sim, pct_v = item["simbolo"], item["pct_24h"]
            prefix = medallas.get(idx, f"#{idx}")
            url_ia = f"{DASHBOARD_BASE_URL}/?coin={sim}&price={item['precio']}&change={pct_v:.2f}"
            url_tr = f"https://www.binance.com/es/trade/{sim}_USDT?type=spot"
            enviar_telegram_mensaje(
                f"{prefix} <b>{sim}</b> (+{pct_v:.2f}%) | ${fmt_precio(item['precio'])} | Vol: {fmt_vol(item.get('volumen_usdt', 0))}\n"
                f"└ 📊 <a href=\"{url_ia}\">Resumen IA</a> | 🔶 <a href=\"{url_tr}\">Tradear</a>",
                topic_id=topic_destino,
            )


if __name__ == "__main__":
    main()
