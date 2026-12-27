import os
import re
import json
import math
import time
import shutil
import tempfile
import statistics
from datetime import datetime, timedelta, timezone
import requests
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ==============================================================================
# CONFIGURACIÓN PRINCIPAL (UNIFICADO SOBRE AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx)
# ==============================================================================
EXCEL_UNIFICADO_FILE = "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx"
EXCEL_UNIFICADO_LEGACY_SPACE = "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA .xlsx"
EXCEL_HISTORICO_BACKUP_FILE = "EXCEL_HISTORICO_BACKUP.xlsx"
EXCEL_AUDITORIA_FILE = EXCEL_UNIFICADO_FILE

HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
RADAR_HISTORIAL_FILE = "radar_pre_explosion_historial.json"
RADAR_BACKUP_FILE = "radar_pre_explosion_backup.json"
ESTADO_PRE_EXP_FILE = "estado_alertas_cripto.json"
AUTOPSIA_CACHE_FILE = "autopsia_ganadoras_cache.json"
DASHBOARD_GANADORAS_IMG = "dashboard_monedas_ganadoras.png"

BACKUP_DIR = "backups_ganadoras"
MAX_BACKUPS_POR_ARCHIVO = 7

DASHBOARD_BASE_URL = os.getenv(
    "DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/"
).strip().rstrip("/")

HOJAS_UNIFICADAS = [
    "NOVIEMBRE 2026",
    "DICIEMBRE 2026",
    "COMPARATIVA_MENSUAL",
    "ASISTENTE_IA_GANADORAS",
    "PARAMETROS_RADAR",
    "DETALLE_OPERACIONES",
    "CRUCE_Y_PATRONES",
    "AUTOPSIA_VIVA_GANADORAS",
]

# Exclusiones explícitas alineadas con Pre-Explosión y Matriz Central
# Incluye tickers congelados/delistados para evitar falsos ganadores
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

ZONA_ART = timezone(timedelta(hours=-3))
UMBRAL_GANADORA_PCT = 5.0
VENTANA_MADURACION_RADAR_DIAS = 10

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "").strip()
TOPIC_ID_GANADORAS = os.getenv("TOPIC_ID_GANADORAS", "").strip()
TOPIC_ID_CENTRAL = os.getenv("TOPIC_ID_CENTRAL", "").strip()
ENVIAR_EXCEL_SIEMPRE = os.getenv("ENVIAR_EXCEL_SIEMPRE", "1").strip()
FORZAR_SEMANAL = os.getenv("FORZAR_SEMANAL", "0").strip()

MESES_ES = {
    1: "ENERO", 2: "FEBRERO", 3: "MARZO", 4: "ABRIL",
    5: "MAYO", 6: "JUNIO", 7: "JULIO", 8: "AGOSTO",
    9: "SEPTIEMBRE", 10: "OCTUBRE", 11: "NOVIEMBRE", 12: "DICIEMBRE"
}

DIAS_SEMANA_ES = {
    0: "LUNES", 1: "MARTES", 2: "MIERCOLES", 3: "JUEVES",
    4: "VIERNES", 5: "SABADO", 6: "DOMINGO"
}


def ahora_art() -> datetime:
    return datetime.now(ZONA_ART)


def crear_backup_archivo(ruta: str, max_backups: int = MAX_BACKUPS_POR_ARCHIVO) -> str:
    """Crea una copia de seguridad con timestamp en BACKUP_DIR y rota copias viejas."""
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


def es_spot_puro(simbolo: str) -> bool:
    s = normalizar_simbolo(simbolo)
    if not s:
        return False
    # FIX: bloquear tickers no ASCII (p. ej. símbolos chinos) o con caracteres raros
    if not s.isascii() or not re.match(r"^[A-Z0-9]+$", s):
        return False
    if s in EXCLUDED_SYNTHETIC_B or s in EXCLUDED_HIGH_CAP:
        return False
    if s not in SPOT_WHITELIST_CONTAINS_UP and any(s.endswith(suf) for suf in LEVERAGED_SUFFIXES):
        return False
    return True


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


def filtrar_congeladas(limpios: list, dias_combinados: dict, fecha_hoy_str: str) -> list:
    """Descarta tickers que repiten exactamente el mismo precio base y actual en >=2 días previos."""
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
    """
    Purga automáticamente filas históricas congeladas:
    cualquier (moneda, base_redondeada, actual_redondeado) repetida en >= min_reps fechas distintas.
    Devuelve (dias_limpios, cantidad_eliminadas).
    """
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
            key = (nom, b, a)
            apariciones.setdefault(key, set()).add(f_str)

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
    """Obtiene precios actuales, variación 24h y volumen con fallback ante bloqueo HTTP 451."""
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

    try:
        cg_url = "https://api.coingecko.com/api/v3/coins/markets"
        params = {
            "vs_currency": "usd",
            "order": "market_cap_desc",
            "per_page": 250,
            "page": 1,
            "sparkline": "false",
            "price_change_percentage": "24h",
        }
        r = requests.get(cg_url, params=params, headers=headers, timeout=25)
        r.raise_for_status()
        coins = r.json()
        resultado = {}
        for c in coins:
            base = normalizar_simbolo(c.get("symbol", ""))
            if not base or not es_spot_puro(base):
                continue
            try:
                precio = float(c.get("current_price") or 0)
                pct = float(c.get("price_change_percentage_24h") or 0)
                vol = float(c.get("total_volume") or 0)
            except Exception:
                continue
            if precio > 0:
                resultado[base] = {
                    "simbolo": base,
                    "par": f"{base}USDT",
                    "precio": precio,
                    "pct_24h": pct,
                    "volumen_usdt": vol,
                }
        if resultado:
            print(f"[INFO] Tickers fallback obtenidos desde CoinGecko ({len(resultado)} monedas)")
            return resultado
    except Exception as e:
        errores.append(f"CoinGecko -> {e}")

    raise RuntimeError("Sin acceso a endpoints de mercado: " + " | ".join(errores))


# ==============================================================================
# BLINDAJE HISTÓRICO DEL RADAR (DETALLE_OPERACIONES + JSON + BACKUPS)
# ==============================================================================
def leer_detalle_operaciones_desde_wb(wb: openpyxl.Workbook) -> list:
    """Extrae todas las filas válidas SPOT_PURO de DETALLE_OPERACIONES."""
    if "DETALLE_OPERACIONES" not in wb.sheetnames:
        return []
    ws = wb["DETALLE_OPERACIONES"]
    registros = []
    for rr in range(2, ws.max_row + 1):
        m_raw = ws.cell(rr, 1).value
        mon = normalizar_simbolo(m_raw)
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
    """Fusiona múltiples fuentes de radar deduplicando por (moneda, fecha_radar) sin perder datos."""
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

    resultado = sorted(mapa.values(), key=lambda r: (r["fecha_radar"], r["moneda"]))
    return resultado


def cargar_semilla_backup_excel() -> list:
    """Si el usuario coloca EXCEL_HISTORICO_BACKUP.xlsx en la raíz, absorbe su DETALLE_OPERACIONES."""
    if not os.path.exists(EXCEL_HISTORICO_BACKUP_FILE):
        return []
    try:
        wb_bk = openpyxl.load_workbook(EXCEL_HISTORICO_BACKUP_FILE, read_only=True, data_only=True)
        filas = leer_detalle_operaciones_desde_wb(wb_bk)
        wb_bk.close()
        if filas:
            print(f"[INFO] Semilla recuperada desde {EXCEL_HISTORICO_BACKUP_FILE}: {len(filas)} filas SPOT_PURO.")
        return filas
    except Exception as e:
        print(f"[WARN] No se pudo leer {EXCEL_HISTORICO_BACKUP_FILE}: {e}")
        return []


# ==============================================================================
# AUTOPSIA VIVA 5M/1H Y SINCRONIZACIÓN CON PRE-EXPLOSIÓN (v5.9 BLINDADA)
# ==============================================================================
def _binance_klines(par: str, interval: str = "5m", limit: int = 288) -> list:
    """Obtiene klines con fallback ante HTTP 451."""
    headers = {"User-Agent": "Mozilla/5.0", "Accept": "application/json"}
    endpoints = [
        "https://data-api.binance.vision/api/v3/klines",
        "https://api-gcp.binance.com/api/v3/klines",
        "https://api1.binance.com/api/v3/klines",
        "https://api.binance.com/api/v3/klines",
    ]
    for url in endpoints:
        try:
            r = requests.get(
                url,
                params={"symbol": par, "interval": interval, "limit": limit},
                headers=headers,
                timeout=15,
            )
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


def sincronizar_radar_con_pre_explosion(radar_hist: list) -> list:
    """Fusiona detecciones limpias sin permitir jamás achicar el historial guardado."""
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
    agregadas = len(limpios) - prev_total_disco

    if len(limpios) < prev_total_disco:
        print(
            f"[GUARD] Se bloqueó sobrescritura de {RADAR_HISTORIAL_FILE}: "
            f"intentaba bajar de {prev_total_disco} a {len(limpios)} registros."
        )
        return en_disco

    guardar_json(RADAR_HISTORIAL_FILE, limpios, hacer_backup=True)
    if agregadas > 0:
        print(
            f"[INFO] Radar sincronizado: +{agregadas} detecciones nuevas "
            f"({len(limpios)} totales)."
        )
    else:
        print(f"[INFO] Radar blindado y al día ({len(limpios)} registros totales).")

    if len(limpios) >= prev_total_backup and len(limpios) > 0:
        guardar_json(RADAR_BACKUP_FILE, limpios, hacer_backup=False)

    return limpios


def analizar_autopsia_5m(simbolo: str, btc_klines_5m: list, btc_map_5m: dict = None) -> dict:
    """Reconstruye hora exacta (ART) de explosión y foto técnica previa al salto."""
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

    # FIX: alinear BTC 1H por timestamp exacto de la vela T0 (evita nulos y desfasajes)
    btc_1h_pct = None
    if btc_map_5m and idx_ign < len(kl5):
        ts_t0 = int(kl5[idx_ign][0])
        ts_1h_antes = ts_t0 - (3600 * 1000)
        b_now = btc_map_5m.get(ts_t0)
        b_prev = btc_map_5m.get(ts_1h_antes)
        if b_now is not None and b_prev is not None and b_prev > 0:
            btc_1h_pct = round(((b_now - b_prev) / b_prev) * 100.0, 2)
    if btc_1h_pct is None and btc_klines_5m and idx_ign < len(btc_klines_5m) and idx_ign >= 12:
        b_now = float(btc_klines_5m[idx_ign][4])
        b_prev = float(btc_klines_5m[idx_ign - 12][4])
        if b_prev > 0:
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
    diagnostico = " + ".join(motivos) if motivos else "IMPULSO ESCALONADO SIN COMPRESIÓN EXTREMA"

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
        "diagnostico": diagnostico,
    }


def actualizar_autopsia_viva(wb: openpyxl.Workbook, datos_hoy: list, fecha_hoy_str: str) -> dict:
    """Crea/actualiza la hoja AUTOPSIA_VIVA_GANADORAS persistiendo la foto previa real."""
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
        print(
            f"[GUARD] Se bloqueó sobrescritura de {AUTOPSIA_CACHE_FILE}: "
            f"intentaba bajar de {prev_keys} a {len(cache)} eventos."
        )
        cache = cache_previo

    ws.delete_rows(1, ws.max_row + 5)
    ws.cell(
        1, 1,
        "AUTOPSIA VIVA DE MONEDAS GANADORAS • HORA EXACTA (ART) + GRÁFICOS PREVIOS + POR QUÉ GANÓ"
    ).font = Font(name="Arial", size=11, bold=True)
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

    print(f"[INFO] {sheet_name} actualizada ({len(cache)} eventos con foto técnica previa).")
    return cache


def extraer_dias_desde_hojas_mensuales(wb: openpyxl.Workbook) -> dict:
    """Extrae cierres diarios { 'YYYY-MM-DD': [ {nombre, base, actual, pct}, ... ] } desde NOVIEMBRE 2026 y DICIEMBRE 2026."""
    dias_extraidos = {}
    mes_a_num = {v: k for k, v in MESES_ES.items()}

    for nombre_hoja in ["NOVIEMBRE 2026", "DICIEMBRE 2026"]:
        if nombre_hoja not in wb.sheetnames:
            continue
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
                except Exception:
                    continue
                mes_num = mes_a_num[mes_txt]
                try:
                    fecha_dt = datetime(2026, mes_num, dia_num)
                except ValueError:
                    continue
                f_str = fecha_dt.strftime("%Y-%m-%d")

                header_r = r + 1
                if header_r > ws.max_row:
                    continue
                col_nombre = c
                col_base = c + 1
                col_actual = c + 2
                col_pct = c + 3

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
                        # FIX ESCALA x100: calcular siempre desde precios reales cuando existen
                        if base_v > 0 and act_v > 0:
                            pct_v = ((act_v - base_v) / base_v) * 100.0
                        elif cell_pct is not None:
                            pct_v = float(cell_pct)
                            num_fmt = str(cell_pct_obj.number_format or "")
                            if "%" in num_fmt:
                                pct_v = pct_v * 100.0
                        else:
                            pct_v = 0.0
                        registros.append({
                            "nombre": nom,
                            "base": base_v,
                            "actual": act_v,
                            "pct": round(pct_v, 4),
                        })
                    except Exception:
                        pass
                    rr += 1

                if registros:
                    if f_str not in dias_extraidos or len(registros) > len(dias_extraidos[f_str]):
                        dias_extraidos[f_str] = registros

    return dias_extraidos


def cargar_o_inicializar_workbook() -> openpyxl.Workbook:
    for candidato in [EXCEL_UNIFICADO_FILE, EXCEL_UNIFICADO_LEGACY_SPACE]:
        if os.path.exists(candidato):
            return openpyxl.load_workbook(candidato)
    wb = openpyxl.Workbook()
    default_ws = wb.active
    default_ws.title = "NOVIEMBRE 2026"
    for h in HOJAS_UNIFICADAS[1:]:
        wb.create_sheet(title=h)
    return wb


def asegurar_hojas_unificadas(wb: openpyxl.Workbook):
    for h in HOJAS_UNIFICADAS:
        if h not in wb.sheetnames:
            wb.create_sheet(title=h)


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

    headers = ["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]
    for idx, h_txt in enumerate(headers):
        cell = ws.cell(start_row + 1, start_col + idx, h_txt)
        cell.font = header_font
        cell.border = borde
        cell.alignment = Alignment(horizontal="center" if idx in (0, 4) else "left")

    # Limpiar los 20 renglones previos del bloque para no dejar filas viejas tras una purga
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
        pct_raw = float(item.get("pct", 0) or 0)
        pct_dec = pct_raw / 100.0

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
    """
    Escribe el bloque RESUMEN SEMANAL (Top 20 monedas únicas de la semana Lunes–Domingo)
    en las columnas AQ:AU (43..47) respetando el estilo visual del libro unificado.
    """
    # Descombinar rango previo si existe para evitar errores en re-ejecuciones
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row == start_row and rng.max_row == start_row and rng.min_col == start_col:
            ws.unmerge_cells(str(rng))

    fill_titulo = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    font_titulo = Font(name="Arial", size=9.5, bold=True, color="78350F")
    header_font = Font(name="Arial", size=9, bold=True)
    data_font = Font(name="Arial", size=9, bold=False)
    thin_side = Side(style="thin", color="D0D7DE")
    borde = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    c_tit = ws.cell(start_row, start_col, "RESUMEN SEMANAL")
    c_tit.font = font_titulo
    c_tit.fill = fill_titulo
    c_tit.alignment = Alignment(horizontal="center", vertical="center")
    for cc_off in range(5):
        ct = ws.cell(start_row, start_col + cc_off)
        ct.fill = fill_titulo
        ct.border = borde
    ws.merge_cells(
        start_row=start_row, start_column=start_col,
        end_row=start_row, end_column=start_col + 4
    )

    headers = ["N°", "NOMBRE", "Base 0%", "$ Actual", "% subida"]
    for idx, h_txt in enumerate(headers):
        cell = ws.cell(start_row + 1, start_col + idx, h_txt)
        cell.font = header_font
        cell.border = borde
        cell.alignment = Alignment(horizontal="center" if idx in (0, 4) else "left")

    # Limpiar los 20 renglones previos del bloque
    for offset in range(20):
        rr_clr = start_row + 2 + offset
        for cc_off in range(5):
            c_clr = ws.cell(rr_clr, start_col + cc_off)
            c_clr.value = None
            c_clr.border = Border()

    # Consolidar por moneda única: conservar la mejor aparición (% subida más alta) de la semana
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

    top_semana = sorted(
        mejores_por_moneda.values(),
        key=lambda x: x["pct"],
        reverse=True
    )[:20]

    for i, item in enumerate(top_semana, start=1):
        rr = start_row + 1 + i
        base = item["base"]
        actual = item["actual"]
        pct_dec = item["pct"] / 100.0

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


def poblar_hoja_diciembre_2026(ws, dias_dict: dict, fecha_corte: datetime):
    if not ws.cell(1, 1).value:
        ws.cell(
            1, 1,
            "MONEDAS GANADORAS • DICIEMBRE 2026 (CIERRES DIARIOS: BASE 0% VS ACTUAL + RESUMEN SEMANAL)"
        ).font = Font(name="Arial", size=11, bold=True)

    lunes_inicio = datetime(2026, 11, 30)
    ultimo_dia = max(fecha_corte.replace(tzinfo=None), datetime(2026, 12, 7))
    fin_grilla = ultimo_dia + timedelta(days=(6 - ultimo_dia.weekday()))

    semana_idx = 0
    cur_lunes = lunes_inicio
    while cur_lunes <= fin_grilla:
        start_row = 3 + (semana_idx * 24)
        items_semana = []
        for d_off in range(7):
            f_dt = cur_lunes + timedelta(days=d_off)
            f_str = f_dt.strftime("%Y-%m-%d")
            start_col = 1 + (d_off * 6)
            if f_str in dias_dict and dias_dict[f_str]:
                escribir_bloque_diario(ws, start_row, start_col, f_dt, dias_dict[f_str])
                items_semana.extend(dias_dict[f_str])
            elif f_dt <= ultimo_dia:
                ws.cell(start_row, start_col, f_dt.day).font = Font(name="Arial", size=10, bold=True)
                ws.cell(
                    start_row, start_col + 1,
                    f"{MESES_ES[f_dt.month]} - {DIAS_SEMANA_ES[f_dt.weekday()]}"
                ).font = Font(name="Arial", size=10, bold=True)

        # Escribir siempre el RESUMEN SEMANAL en col 43 (AQ:AU)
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
            rec = {
                "fecha": f_str,
                "mes_clave": mes_clave,
                "nombre": nom,
                "base": base,
                "actual": actual,
                "pct": pct,
                "spot": spot,
            }
            registros_por_mes[mes_clave]["items"].append(rec)

            st = todas_las_monedas_stats.setdefault(nom, {
                "moneda": nom,
                "tipo": "SPOT_PURO" if spot else "NO_SPOT",
                "veces_win": 0,
                "primera_win": f_str,
                "ult_win": f_str,
                "precios_base": [],
                "precios_actual": [],
                "pcts": [],
                "fechas_win": [],
            })
            st["veces_win"] += 1
            if f_str < st["primera_win"]:
                st["primera_win"] = f_str
            if f_str > st["ult_win"]:
                st["ult_win"] = f_str
            if base > 0:
                st["precios_base"].append(base)
            if actual > 0:
                st["precios_actual"].append(actual)
            st["pcts"].append(pct)
            st["fechas_win"].append((f_str, pct, actual))

    ws_comp = wb["COMPARATIVA_MENSUAL"]
    ws_comp.delete_rows(1, ws_comp.max_row + 5)
    ws_comp.cell(1, 1, "RESUMEN COMPARATIVO POR MES • CIERRES DIARIOS GANADORAS").font = Font(name="Arial", size=11, bold=True)
    headers_comp = [
        "MES", "DÍAS AUDITADOS", "REGISTROS TOTALES", "MONEDAS ÚNICAS",
        "SPOT PURO / NO SPOT", "PROMEDIO SUBIDA %", "MEDIANA SUBIDA %", "MÁXIMA SUBIDA %"
    ]
    for c_i, h in enumerate(headers_comp, 1):
        ws_comp.cell(3, c_i, h).font = Font(name="Arial", size=10, bold=True)

    todos_pcts = []
    total_dias = 0
    total_regs = 0
    total_monedas_unicas = set()
    total_spot = 0
    total_nospot = 0

    orden_meses = [m for m in ["NOVIEMBRE 2026", "DICIEMBRE 2026"] if m in registros_por_mes] + [
        m for m in sorted(registros_por_mes.keys()) if m not in ("NOVIEMBRE 2026", "DICIEMBRE 2026")
    ]

    row_c = 4
    for m_clave in orden_meses:
        info = registros_por_mes[m_clave]
        n_dias = len(info["dias"])
        items = info["items"]
        n_regs = len(items)
        unicas = {x["nombre"] for x in items}
        n_spot = sum(1 for x in items if x["spot"])
        n_nospot = n_regs - n_spot
        pcts = [x["pct"] for x in items if x["pct"] is not None]

        prom = round(statistics.mean(pcts), 2) if pcts else 0.0
        med = round(statistics.median(pcts), 2) if pcts else 0.0
        mx = round(max(pcts), 2) if pcts else 0.0

        ws_comp.cell(row_c, 1, m_clave)
        ws_comp.cell(row_c, 2, n_dias)
        ws_comp.cell(row_c, 3, n_regs)
        ws_comp.cell(row_c, 4, len(unicas))
        ws_comp.cell(row_c, 5, f"{n_spot} / {n_nospot}")
        ws_comp.cell(row_c, 6, prom)
        ws_comp.cell(row_c, 7, med)
        ws_comp.cell(row_c, 8, mx)

        todos_pcts.extend(pcts)
        total_dias += n_dias
        total_regs += n_regs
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
        print(
            f"[GUARD] Se protegió DETALLE_OPERACIONES: tenía {len(existentes_det)} filas "
            f"y la actualización proponía {len(radar_final)}."
        )
        radar_final = existentes_det

    # FIX CRUCE TEMPORAL: buscar exclusivamente wins con fecha >= fecha_radar (nunca del pasado)
    wins_por_moneda = {
        nom: sorted(st["fechas_win"], key=lambda x: x[0])
        for nom, st in todas_las_monedas_stats.items()
    }

    def buscar_win_posterior(mon: str, f_rad_str: str):
        for f_w, pct_w, p_w in wins_por_moneda.get(mon, []):
            if f_w >= f_rad_str:
                return (f_w, pct_w, p_w)
        return None

    aciertos = 0
    aciertos_mismo_dia = 0
    pendientes = 0
    expiradas = 0
    demoras_acierto = []
    subidas_dia_ganadora = []

    if radar_final:
        ws_det.delete_rows(1, ws_det.max_row + 5)
        headers_det = [
            "MONEDA", "TIPO", "CATEGORÍA", "FECHA RADAR", "PRECIO RADAR",
            "ESTADO", "FECHA GANADORA", "PRECIO GANADORA", "SUBIDA DESDE RADAR %",
            "RESULTADO DESDE RADAR", "SUBIDA DÍA GANADORA %", "DÍAS DEMORA (ACIERTO)",
            "DÍAS ESPERA (PEND/EXP)"
        ]
        for c_i, h in enumerate(headers_det, 1):
            ws_det.cell(1, c_i, h).font = Font(name="Arial", size=10, bold=True)

        r_idx = 2
        for entry in radar_final:
            mon = normalizar_simbolo(entry.get("moneda") or entry.get("simbolo") or "")
            if not mon or not es_spot_puro(mon):
                continue
            tipo = "SPOT_PURO"
            cat = entry.get("categoria") or "🏆 TOP ORO"
            f_rad = str(entry.get("fecha_radar") or entry.get("fecha") or ahora_dt.strftime("%Y-%m-%d"))[:10]
            try:
                p_rad = float(entry.get("precio_radar") or entry.get("precio") or 0)
            except Exception:
                p_rad = 0.0

            win_info = buscar_win_posterior(mon, f_rad)
            f_gan = ""
            p_gan = ""
            sub_radar = ""
            res_radar = ""
            sub_dia_gan = ""
            dias_dem = ""
            dias_esp = ""

            try:
                dt_rad = datetime.strptime(f_rad, "%Y-%m-%d")
            except Exception:
                dt_rad = ahora_dt.replace(tzinfo=None)

            win_valido = False
            if win_info:
                f_gan_tmp, pct_gan, precio_gan = win_info
                try:
                    dt_gan = datetime.strptime(f_gan_tmp, "%Y-%m-%d")
                    dem = (dt_gan - dt_rad).days
                except Exception:
                    dem = -1

                if dem >= 0:
                    win_valido = True
                    f_gan = f_gan_tmp
                    p_gan = precio_gan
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

            vals = [mon, tipo, cat, f_rad, p_rad, estado, f_gan, p_gan, sub_radar, res_radar, sub_dia_gan, dias_dem, dias_esp]
            for c_i, val in enumerate(vals, 1):
                ws_det.cell(r_idx, c_i, val)
            r_idx += 1

        total_det = aciertos + aciertos_mismo_dia + pendientes + expiradas
        cerradas = aciertos + expiradas
        # FIX: no mostrar un 100.0% engañoso si aún no hay señales expiradas (>10d)
        if cerradas > 0 and expiradas > 0:
            efectividad = f"{(aciertos / cerradas * 100):.1f}%"
        elif cerradas > 0 and expiradas == 0:
            efectividad = "En maduración (0 exp)"
        else:
            efectividad = "0.0%"

        conversion = f"{(aciertos / total_det * 100):.1f}%" if total_det > 0 else "0.0%"
        prom_dem = f"{statistics.mean(demoras_acierto):.1f} días" if demoras_acierto else "0.0 días"
        med_dem = f"{statistics.median(demoras_acierto):.1f} días" if demoras_acierto else "0.0 días"
        p75_dem = "0.0 días"
        if demoras_acierto:
            s_dem = sorted(demoras_acierto)
            idx75 = min(len(s_dem) - 1, max(0, math.ceil(0.75 * len(s_dem)) - 1))
            p75_dem = f"{float(s_dem[idx75]):.1f} días"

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
            if m_val not in radar_first_date or f_val < radar_first_date[m_val]:
                radar_first_date[m_val] = f_val

    ws_cruce.delete_rows(1, ws_cruce.max_row + 5)
    ws_cruce.cell(1, 1, "CRUCE GANADORAS VS PRE-EXPLOSIÓN • PRECIOS BASE/MÍN/MÁX, LATERALIZACIÓN Y ANTICIPACIÓN").font = Font(name="Arial", size=11, bold=True)
    headers_cruce = [
        "MONEDA", "TIPO", "VECES WIN", "1ª WIN", "ÚLT. WIN", "$ BASE", "$ MÍNIMO",
        "$ MÁXIMO", "$ ACTUAL", "POS. RANGO", "ESTADO ESTRUCTURA", "EN RADAR PRE-EXP",
        "1ª FECHA RADAR", "ANTICIPACIÓN", "SECUENCIA COLORES", "PROB. REBOTE"
    ]
    for c_i, h in enumerate(headers_cruce, 1):
        ws_cruce.cell(3, c_i, h).font = Font(name="Arial", size=10, bold=True)

    monedas_ordenadas = sorted(
        todas_las_monedas_stats.values(),
        key=lambda x: (-x["veces_win"], x["moneda"])
    )

    r_cruce = 4
    ia_rows = []
    for st in monedas_ordenadas:
        mon = st["moneda"]
        tipo = st["tipo"]
        veces = st["veces_win"]
        w1 = st["primera_win"]
        w_ult = st["ult_win"]
        p_base = st["precios_base"][0] if st["precios_base"] else (st["precios_actual"][0] if st["precios_actual"] else 0.0)
        todos_precios = st["precios_base"] + st["precios_actual"]
        p_min = min(todos_precios) if todos_precios else 0.0
        p_max = max(todos_precios) if todos_precios else 0.0
        ult_orden = sorted(st["fechas_win"], key=lambda x: x[0])
        p_act = ult_orden[-1][2] if ult_orden and ult_orden[-1][2] > 0 else (st["precios_actual"][-1] if st["precios_actual"] else p_base)
        hoy_pct = ult_orden[-1][1] if ult_orden else 0.0

        pos_rango = round((p_act - p_min) / (p_max - p_min), 3) if p_max > p_min else 0.0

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
            try:
                d_ant = (datetime.strptime(w1, "%Y-%m-%d") - datetime.strptime(f_rad_1, "%Y-%m-%d")).days
                if d_ant > 0:
                    antic = f"{d_ant}d antes"
                elif d_ant == 0:
                    antic = "0d (Mismo día)"
                else:
                    antic = f"Post-win ({abs(d_ant)}d)"
            except Exception:
                antic = "-"

        sec_col = "✅ CERRADA_GANADORA_V82" if mon in radar_first_date else "Fuera de radar previo"
        prob_reb = f"{min(95, max(60, 68 + veces * 6))}%" if tipo == "SPOT_PURO" else "-"

        vals_c = [
            mon, tipo, veces, w1, w_ult, p_base, p_min, p_max, p_act,
            pos_rango, estado_est, en_radar, f_rad_1, antic, sec_col, prob_reb
        ]
        for c_i, val in enumerate(vals_c, 1):
            ws_cruce.cell(r_cruce, c_i, val)
        r_cruce += 1

        max_mes_pct = round(max(st["pcts"]), 2) if st["pcts"] else 0.0
        retroceso_pico = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0
        puntaje = 11 + (veces * 6) + (5 if tipo == "SPOT_PURO" else 0)
        if tipo != "SPOT_PURO":
            estado_tac = "FILTRO_NO_SPOT_PURO"
            accion = "EXCLUIR_OPERATIVA_SPOT"
            dictamen = "Ticker con estructura no Spot pura; excluir de entradas Spot USDT."
        elif retroceso_pico <= -25.0:
            estado_tac = "REINCIDENTE_RETROCESO_PROFUNDO"
            accion = "VIGILAR_PISO_NO_APURAR"
            dictamen = f"Retroceso profundo ({retroceso_pico:.1f}%) desde máximo; vigilar piso y volumen."
        elif hoy_pct >= 15.0:
            estado_tac = "IMPULSO_EXTENDIDO"
            accion = "NO_PERSEGUIR_ESPERAR_RETEST"
            dictamen = f"Subida extendida (+{hoy_pct:.1f}%); no perseguir en techo, esperar apoyo."
        elif veces >= 2:
            estado_tac = "REINCIDENTE_EN_DESCANSO"
            accion = "VIGILAR_APOYO_SOPORTE"
            dictamen = f"Reincidente ({veces}x, máx +{max_mes_pct:.2f}%); vigilar apoyo en soporte."
        else:
            estado_tac = "GANADORA_PUNTUAL"
            accion = "OBSERVAR_CONTINUIDAD"
            dictamen = f"Aparición puntual (+{max_mes_pct:.2f}%); validar volumen antes de operar."

        ia_rows.append((
            puntaje, veces,
            [
                mon, tipo, veces, 1 if veces >= 2 else 0,
                round(max_mes_pct / 100.0, 4), p_act, round(hoy_pct / 100.0, 4),
                round(retroceso_pico / 100.0, 4), puntaje, estado_tac, accion, dictamen
            ]
        ))

    ia_rows.sort(key=lambda x: (-x[0], -x[1], x[2][0]))
    ws_ia.delete_rows(1, ws_ia.max_row + 5)
    ws_ia.cell(1, 1, "ASISTENTE IA • ETAPA MONEDAS GANADORAS (REINCIDENCIA MENSUAL + SEGUNDA OLA + REPORTE MATRIZ)").font = Font(name="Arial", size=11, bold=True)
    ws_ia.cell(2, 1, f"Diagnóstico Global IA ({ahora_dt.strftime('%Y-%m-%d %H:%M:%S')} ART): Universo consolidado de {len(monedas_ordenadas)} monedas en libro unificado.")
    headers_ia = [
        "MONEDA", "TIPO", "VECES MES", "VECES SEM", "MÁX MES %", "ACTUAL $",
        "HOY %", "RETROCESO PICO %", "PUNTAJE MATRIZ", "ESTADO TÁCTICO", "ACCIÓN SUGERIDA", "DICTAMEN ASISTENTE IA"
    ]
    for c_i, h in enumerate(headers_ia, 1):
        ws_ia.cell(4, c_i, h).font = Font(name="Arial", size=10, bold=True)

    for idx_ia, (_, _, row_vals) in enumerate(ia_rows[:40], start=5):
        for c_i, val in enumerate(row_vals, 1):
            cell = ws_ia.cell(idx_ia, c_i, val)
            if c_i in (5, 7, 8) and isinstance(val, (int, float)):
                cell.number_format = "0.00%"


# ==============================================================================
# VIÑETAS CONTINUAS (MISMO RADAR QUE CRUCE_Y_PATRONES + AUTOPSIA REAL 5M/1H)
# ==============================================================================
def _construir_mapa_radar_unificado(wb: openpyxl.Workbook, radar_hist: list) -> dict:
    """Combina DETALLE_OPERACIONES y radar_hist para evitar desfasajes ✅ SÍ vs ➖ NO."""
    radar_map = {}
    if isinstance(radar_hist, list):
        for r in radar_hist:
            m = normalizar_simbolo(r.get("moneda") or r.get("simbolo") or "")
            if m and es_spot_puro(m):
                f_r = str(r.get("fecha_radar") or r.get("fecha") or "")[:10]
                if m not in radar_map or (f_r and f_r < str(radar_map[m].get("fecha_radar") or "9999")):
                    radar_map[m] = r
    if "DETALLE_OPERACIONES" in wb.sheetnames:
        ws_det = wb["DETALLE_OPERACIONES"]
        for rr in range(2, ws_det.max_row + 1):
            m = normalizar_simbolo(ws_det.cell(rr, 1).value)
            if not m or not es_spot_puro(m):
                continue
            f_r = str(ws_det.cell(rr, 4).value or "")[:10]
            p_r = ws_det.cell(rr, 5).value or 0
            est = str(ws_det.cell(rr, 6).value or "EN RADAR")
            if m not in radar_map or (f_r and f_r < str(radar_map[m].get("fecha_radar") or "9999")):
                radar_map[m] = {
                    "moneda": m,
                    "fecha_radar": f_r,
                    "precio_radar": p_r,
                    "estado": est,
                }
    return radar_map


def _vinetas_aparicion(
    fecha_str: str,
    item: dict,
    win_n: int,
    win_tot: int,
    prev_info: tuple | None,
    radar_info: dict | None,
    autopsia_info: dict | None,
):
    base = float(item.get("base", 0) or 0)
    actual = float(item.get("actual", 0) or 0)
    pct = float(item.get("pct", 0) or 0)

    if prev_info:
        d_prev, v_prev = prev_info
        prev_txt = f"{d_prev}d (var {v_prev}%)"
    else:
        prev_txt = "Sin win previo"

    v_hist = (
        f"• Win {win_n}/{win_tot} ({fecha_str}) | Base {fmt_precio(base)} -> Cierre {fmt_precio(actual)} (+{pct:.2f}%)\n"
        f"• Ritmo vs win previo: {prev_txt}"
    )

    if radar_info:
        f_rad = str(radar_info.get("fecha_radar") or radar_info.get("fecha") or "-")[:10]
        p_rad = radar_info.get("precio_radar") or radar_info.get("precio") or "-"
        est_rad = radar_info.get("estado") or "EN RADAR"
        v_rad = (
            f"• En Radar Pre-Explosión: ✅ SÍ ({f_rad} @ {fmt_precio(p_rad)})\n"
            f"• Estado radar: {est_rad}"
        )
        v_buy = (
            f"• Cuándo comprar: Rebote / retesteo tras retroceso o compresión en zona de radar\n"
            f"• Dónde comprar: Entre base/soporte {fmt_precio(base)} y referencia radar {fmt_precio(p_rad)}\n"
            f"• Regla: Esperar piso y volumen en 5m/15m; escalonar cebos sin perseguir vela verde"
        )
    else:
        v_rad = "• En Radar Pre-Explosión: ➖ NO\n• Sin detección previa en radar"
        v_buy = (
            f"• Cuándo comprar: Tras retroceso y confirmación de piso/retesteo\n"
            f"• Dónde comprar: Por debajo de base {fmt_precio(base)} en apoyo validado\n"
            f"• Regla: Validar estructura en 1H/4H y volumen en 5m/15m antes de entrar"
        )

    if autopsia_info:
        v_graf = (
            f"• Quiebre (ART): +5% {autopsia_info.get('hora_quiebre_5', '-')} | "
            f"+8% {autopsia_info.get('hora_quiebre_8', '-')} | Pico {autopsia_info.get('hora_pico', '-')}\n"
            f"• Por qué ganó: {autopsia_info.get('diagnostico', '-')}"
        )
    else:
        v_graf = (
            "• Gráficos 5m–1D: Sin autopsia 5m guardada para esta fecha previa\n"
            "• Estado continuo: Activo — se captura en cada nueva ganadora diaria"
        )
    return v_hist, v_rad, v_buy, v_graf


def actualizar_vinetas_continuas(wb: openpyxl.Workbook, dias_dict: dict, radar_hist: list, autopsia_cache: dict = None):
    """Agrega y actualiza de forma continua VINETAS_HISTORIAL_GANADORAS y VINETAS_PERFIL_MONEDA."""
    for h_name in ["VINETAS_HISTORIAL_GANADORAS", "VINETAS_PERFIL_MONEDA"]:
        if h_name not in wb.sheetnames:
            wb.create_sheet(title=h_name)

    radar_map = _construir_mapa_radar_unificado(wb, radar_hist)
    acache = autopsia_cache if isinstance(autopsia_cache, dict) else {}

    ws_vh = wb["VINETAS_HISTORIAL_GANADORAS"]
    ws_vh.delete_rows(1, ws_vh.max_row + 5)
    ws_vh.cell(1, 1, "HISTORIAL CONTINUO DE MONEDAS GANADORAS EN VIÑETAS").font = Font(name="Arial", size=11, bold=True)
    headers_vh = [
        "DÍA ATRÁS", "FECHA", "MONEDA", "TIPO", "SUBIDA %",
        "HISTORIAL Y CICLO (VIÑETAS)",
        "CRUCE PRE-EXPLOSIÓN (VIÑETAS)",
        "CUÁNDO Y DÓNDE COMPRAR EN REBOTE (VIÑETAS)",
        "GRÁFICOS 5m–1D Y AUTOPSIA (VIÑETAS)"
    ]
    for c_i, h in enumerate(headers_vh, 1):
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
        items_ord = sorted(dias_dict[f_str], key=lambda x: float(x.get("pct", 0) or 0))
        for it in items_ord:
            m = normalizar_simbolo(it.get("nombre", ""))
            if not m:
                continue
            hist_m = apariciones_mon.get(m, [])
            win_tot = len(hist_m)
            win_n = next((i + 1 for i, (fd, _) in enumerate(hist_m) if fd == f_str), 1)
            prev_info = None
            if win_n > 1:
                f_prev, it_prev = hist_m[win_n - 2]
                try:
                    d_p = (datetime.strptime(f_str, "%Y-%m-%d") - datetime.strptime(f_prev, "%Y-%m-%d")).days
                except Exception:
                    d_p = "-"
                p_prev = float(it_prev.get("actual", 0) or 0)
                p_act = float(it.get("actual", 0) or 0)
                v_p = round(((p_act - p_prev) / p_prev) * 100.0, 2) if p_prev > 0 else "-"
                prev_info = (d_p, v_p)

            aut_info = acache.get(f"{f_str}|{m}")
            vh, vr, vb, vg = _vinetas_aparicion(f_str, it, win_n, win_tot, prev_info, radar_map.get(m), aut_info)
            tipo = "SPOT_PURO" if es_spot_puro(m) else "NO_SPOT"
            pct_v = float(it.get("pct", 0) or 0)
            pct_dec = pct_v / 100.0

            vals = [idx_dia, f_str, m, tipo, pct_dec, vh, vr, vb, vg]
            for c_i, val in enumerate(vals, 1):
                cell = ws_vh.cell(fila_h, c_i, val)
                if c_i in (6, 7, 8, 9):
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                if c_i == 5 and isinstance(val, (int, float)):
                    cell.number_format = "+0.00%;-0.00%;0.00%"
            ws_vh.row_dimensions[fila_h].height = 46
            fila_h += 1

    ws_vp = wb["VINETAS_PERFIL_MONEDA"]
    ws_vp.delete_rows(1, ws_vp.max_row + 5)
    ws_vp.cell(1, 1, "PERFIL POR MONEDA EN VIÑETAS (HISTORIAL + PRE-EXPLOSIÓN + REBOTE)").font = Font(name="Arial", size=11, bold=True)
    headers_vp = [
        "N°", "MONEDA", "TIPO", "TOTAL WINS", "ÚLT. WIN",
        "RESUMEN HISTORIAL (VIÑETAS)",
        "CRUCE PRE-EXPLOSIÓN Y ZONA DE COMPRA (VIÑETAS)"
    ]
    for c_i, h in enumerate(headers_vp, 1):
        ws_vp.cell(3, c_i, h).font = Font(name="Arial", size=10, bold=True)

    monedas_ord = sorted(apariciones_mon.keys(), key=lambda x: (-len(apariciones_mon[x]), x))
    fila_p = 4
    for idx_m, m in enumerate(monedas_ord, start=1):
        hist_m = apariciones_mon[m]
        tw = len(hist_m)
        primera_f, _ = hist_m[0]
        ult_f, ult_it = hist_m[-1]
        pcts_m = []
        precios_m = []
        for _, it_m in hist_m:
            b_m = float(it_m.get("base", 0) or 0)
            a_m = float(it_m.get("actual", 0) or 0)
            p_m = float(it_m.get("pct", 0) or 0)
            pcts_m.append(p_m)
            if b_m > 0:
                precios_m.append(b_m)
            if a_m > 0:
                precios_m.append(a_m)

        prom_s = statistics.mean(pcts_m) if pcts_m else 0.0
        min_ref = min(precios_m) if precios_m else float(ult_it.get("base", 0) or 0)
        r_inf = radar_map.get(m)
        rad_txt = (
            f"✅ SÍ ({str(r_inf.get('fecha_radar') or r_inf.get('fecha') or '-')[:10]} @ {fmt_precio(r_inf.get('precio_radar') or r_inf.get('precio') or '-')})"
            if r_inf else "➖ NO"
        )

        vh_m = (
            f"• Wins: {tw} | Rango: {primera_f} -> {ult_f}\n"
            f"• Suba promedio: +{prom_s:.2f}% | Mínimo ref.: {fmt_precio(min_ref)}"
        )
        vc_m = (
            f"• Radar Pre-Explosión: {rad_txt}\n"
            f"• Rebote / Compra: Vigilar apoyo cerca de {fmt_precio(min_ref)} tras retroceso y confirmar volumen en 5m/15m"
        )

        vals_p = [idx_m, m, "SPOT_PURO" if es_spot_puro(m) else "NO_SPOT", tw, ult_f, vh_m, vc_m]
        for c_i, val in enumerate(vals_p, 1):
            cell = ws_vp.cell(fila_p, c_i, val)
            if c_i in (6, 7):
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws_vp.row_dimensions[fila_p].height = 42
        fila_p += 1


# ==============================================================================
# CRUCE DIARIO INCREMENTAL: GANADORAS SPOT vs. CAZADOR TÁCTICO
# ==============================================================================
def actualizar_cruce_cazador_diario(
    wb: openpyxl.Workbook, dias_dict: dict, radar_hist: list, fecha_hoy_str: str
):
    """
    Alimenta de forma incremental:
    - 1_RESUMEN_DIARIO_OCT_DIC (1 fila por fecha nueva al inicio de la tabla)
    - 2_DETALLE_DIARIO_COMPLETO (ganadoras del día cruzadas contra Cazador 0-30d)
    - 4_AUDITORIA_NO_DETECTADAS (agrega/actualiza monedas escapadas)
    Además repara fórmulas de % en 1_RESUMEN_DIARIO_OCT_DIC y rangos dinámicos en 0_DASHBOARD_RESUMEN.
    """
    req_sheets = [
        "1_RESUMEN_DIARIO_OCT_DIC",
        "2_DETALLE_DIARIO_COMPLETO",
        "4_AUDITORIA_NO_DETECTADAS",
    ]
    if any(s not in wb.sheetnames for s in req_sheets):
        print("[INFO] Pestañas de Cazador no presentes aún en el Excel; omitiendo cruce incremental.")
        return

    items_hoy = dias_dict.get(fecha_hoy_str, [])
    if not items_hoy:
        return

    # 1. Construir índice de detecciones Cazador (radar_hist + DETALLE_OPERACIONES)
    fuente_radar = fusionar_y_deduplicar_radar(
        [radar_hist or [], leer_detalle_operaciones_desde_wb(wb)]
    )
    caz_por_mon = {}
    for r in fuente_radar:
        m = normalizar_simbolo(r.get("moneda") or r.get("simbolo") or "")
        if not m or not es_spot_puro(m):
            continue
        f_r = str(r.get("fecha_radar") or r.get("fecha") or "")[:10]
        if not re.match(r"^\d{4}-\d{2}-\d{2}$", f_r):
            continue
        est = str(r.get("estado") or "").upper()
        cat = str(r.get("categoria") or "").upper()
        es_roja = ("ROJO" in est or "ROJA" in est or "ROJO" in cat or "ROJA" in cat)
        info = caz_por_mon.setdefault(m, {"fechas": [], "roja_fechas": []})
        info["fechas"].append(f_r)
        if es_roja:
            info["roja_fechas"].append(f_r)

    try:
        dt_hoy = datetime.strptime(fecha_hoy_str, "%Y-%m-%d")
    except Exception:
        dt_hoy = ahora_art().replace(tzinfo=None)
    mes_txt = f"{dt_hoy.year}-{dt_hoy.month:02d}"
    dia_sem = DIAS_SEMANA_ES[dt_hoy.weekday()].capitalize()

    # 2. Actualizar 2_DETALLE_DIARIO_COMPLETO (evitar duplicar fecha_hoy_str)
    ws_det = wb["2_DETALLE_DIARIO_COMPLETO"]
    fechas_det_existentes = set()
    for rr in range(5, ws_det.max_row + 1):
        fv = str(ws_det.cell(rr, 1).value or "").strip()[:10]
        if fv:
            fechas_det_existentes.add(fv)

    detectadas_0_30 = 0
    rojas_0_30 = 0
    solo_verde_amar = 0
    no_detectadas = 0
    escapadas_hoy = []

    nuevas_filas_det = []
    for idx, it in enumerate(
        sorted(items_hoy, key=lambda x: float(x.get("pct", 0) or 0), reverse=True),
        start=1,
    ):
        mon = normalizar_simbolo(it.get("nombre", ""))
        if not mon or not es_spot_puro(mon):
            continue
        pct_dec = float(it.get("pct", 0) or 0) / 100.0
        c_info = caz_por_mon.get(mon)
        en_caz = "❌ NO"
        estado_dia = "SIN AVISO"
        paso_roja = "➖ NO"
        reg_hist = len(c_info["fechas"]) if c_info else 0
        f_1ra = min(c_info["fechas"]) if (c_info and c_info["fechas"]) else "—"
        lag = "—"
        diag = "ESCAPADA (<0d / Nunca)"
        patron = "Revisar filtro/cupo"

        if c_info and c_info["fechas"]:
            fechas_validas = []
            for fc in c_info["fechas"]:
                try:
                    d_diff = (dt_hoy - datetime.strptime(fc, "%Y-%m-%d")).days
                    if 0 <= d_diff <= 30:
                        fechas_validas.append((d_diff, fc))
                except Exception:
                    continue
            if fechas_validas:
                en_caz = "✅ SÍ"
                detectadas_0_30 += 1
                lag = min(d for d, _ in fechas_validas)
                roja_en_30 = any(
                    0 <= (dt_hoy - datetime.strptime(fr, "%Y-%m-%d")).days <= 30
                    for fr in c_info["roja_fechas"]
                )
                if roja_en_30:
                    paso_roja = "✅ SÍ"
                    estado_dia = "ROJA"
                    rojas_0_30 += 1
                    diag = "CAPTURADA (ROJA)"
                    patron = "OK — En flujo"
                else:
                    estado_dia = "VERDE/AMARILLA"
                    solo_verde_amar += 1
                    diag = "CAPTURADA (SOLO V/A)"
                    patron = "Carril rápido AMARILLO"
            else:
                no_detectadas += 1
                escapadas_hoy.append((mon, it))
        else:
            no_detectadas += 1
            escapadas_hoy.append((mon, it))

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

    # 3. Actualizar 1_RESUMEN_DIARIO_OCT_DIC (1 fila por fecha si no existe ya)
    ws_res = wb["1_RESUMEN_DIARIO_OCT_DIC"]
    fechas_res_existentes = set()
    for rr in range(5, ws_res.max_row + 1):
        fv = str(ws_res.cell(rr, 1).value or "").strip()[:10]
        if fv:
            fechas_res_existentes.add(fv)

    total_hoy = detectadas_0_30 + no_detectadas
    if fecha_hoy_str not in fechas_res_existentes and total_hoy > 0:
        ws_res.insert_rows(5, amount=1)
        pct_det = (detectadas_0_30 / total_hoy) if total_hoy > 0 else 0.0
        pct_roja = (rojas_0_30 / total_hoy) if total_hoy > 0 else 0.0
        obs = (
            "100% capturado en Cazador"
            if no_detectadas == 0
            else f"{no_detectadas} alt(s) real(es) escapada(s)"
        )
        fila_res = [
            fecha_hoy_str, mes_txt, dia_sem, total_hoy, detectadas_0_30, pct_det,
            rojas_0_30, pct_roja, solo_verde_amar, no_detectadas, no_detectadas,
            0, 0, 0, obs,
        ]
        for c_i, val in enumerate(fila_res, start=1):
            cell = ws_res.cell(5, c_i, val)
            if c_i in (6, 8):
                cell.number_format = "0.0%"

    # 4. Actualizar 4_AUDITORIA_NO_DETECTADAS con escapes nuevos
    ws_nd = wb["4_AUDITORIA_NO_DETECTADAS"]
    if fecha_hoy_str not in fechas_det_existentes and escapadas_hoy:
        mapa_nd = {}
        for rr in range(5, ws_nd.max_row + 1):
            m_ex = normalizar_simbolo(ws_nd.cell(rr, 1).value)
            if m_ex:
                mapa_nd[m_ex] = rr
        for mon, it in escapadas_hoy:
            pct_dec = float(it.get("pct", 0) or 0) / 100.0
            base_v = float(it.get("base", 0) or 0)
            act_v = float(it.get("actual", 0) or 0)
            if mon in mapa_nd:
                rr_ex = mapa_nd[mon]
                veces_prev = int(ws_nd.cell(rr_ex, 3).value or 0)
                ws_nd.cell(rr_ex, 3, veces_prev + 1)
                ws_nd.cell(rr_ex, 5, fecha_hoy_str)
                max_prev = float(ws_nd.cell(rr_ex, 6).value or 0)
                if pct_dec > max_prev:
                    ws_nd.cell(rr_ex, 6, pct_dec)
                    ws_nd.cell(rr_ex, 7, base_v)
                    ws_nd.cell(rr_ex, 8, act_v)
            else:
                new_r = ws_nd.max_row + 1
                ws_nd.cell(new_r, 1, mon)
                ws_nd.cell(new_r, 2, "Altcoin Real — Filtro/Cupo")
                ws_nd.cell(new_r, 3, 1)
                ws_nd.cell(new_r, 4, fecha_hoy_str)
                ws_nd.cell(new_r, 5, fecha_hoy_str)
                c_pct = ws_nd.cell(new_r, 6, pct_dec)
                c_pct.number_format = "0.00%"
                ws_nd.cell(new_r, 7, base_v)
                ws_nd.cell(new_r, 8, act_v)
                ws_nd.cell(new_r, 9, "—")
                ws_nd.cell(new_r, 10, 0)
                ws_nd.cell(new_r, 11, "Revisar MAX_VERDES_DIA / cambio +16%")

    # 5. Reparar fórmulas de % Detección (F) y % ROJA (H) tras insert_rows()
    for rr in range(5, ws_res.max_row + 1):
        if ws_res.cell(rr, 1).value:
            c_f = ws_res.cell(rr, 6, f"=IF(D{rr}>0,E{rr}/D{rr},0)")
            c_h = ws_res.cell(rr, 8, f"=IF(D{rr}>0,G{rr}/D{rr},0)")
            c_f.number_format = "0.0%"
            c_h.number_format = "0.0%"

    # 6. Actualizar rangos dinámicos en 0_DASHBOARD_RESUMEN
    if "0_DASHBOARD_RESUMEN" in wb.sheetnames:
        ws_dash = wb["0_DASHBOARD_RESUMEN"]
        max_r_res = max(69, ws_res.max_row)
        max_r_det = max(798, ws_det.max_row)
        for row in ws_dash.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    val = re.sub(
                        r"('1_RESUMEN_DIARIO_OCT_DIC'![A-Z]+)5:[A-Z]+\d+",
                        lambda m: f"{m.group(1)}5:{m.group(1).split('!')[-1]}{max_r_res}",
                        cell.value,
                    )
                    val = re.sub(
                        r"('2_DETALLE_DIARIO_COMPLETO'!N)5:N\d+",
                        rf"\g<1>5:N{max_r_det}",
                        val,
                    )
                    cell.value = val

    print(
        f"[INFO] Cruce Cazador actualizado ({fecha_hoy_str}): "
        f"{detectadas_0_30}/{total_hoy} detectadas ({rojas_0_30} ROJA, {no_detectadas} escapadas)."
    )


def generar_excel_auditoria(datos_hoy: list = None, fecha_hoy_str: str = None) -> tuple:
    ahora_dt = ahora_art()
    if not fecha_hoy_str:
        fecha_hoy_str = ahora_dt.strftime("%Y-%m-%d")

    wb = cargar_o_inicializar_workbook()
    asegurar_hojas_unificadas(wb)

    historial_json = cargar_json(HISTORIAL_GANADORAS_FILE, {})
    if not isinstance(historial_json, dict):
        historial_json = {}

    dias_excel = extraer_dias_desde_hojas_mensuales(wb)
    dias_combinados = {}

    for f_str, lista in dias_excel.items():
        if lista:
            dias_combinados[f_str] = lista

    for f_str, lista in historial_json.items():
        if not isinstance(lista, list) or not lista:
            continue
        # FIX SPOT_PURO: filtrar también al cargar historial_json
        validos = [
            it for it in lista
            if isinstance(it, dict)
            and es_spot_puro(normalizar_simbolo(it.get("nombre") or it.get("simbolo") or ""))
        ]
        if validos and (f_str not in dias_combinados or len(validos) > len(dias_combinados[f_str])):
            dias_combinados[f_str] = validos

    # FIX PURGA HISTÓRICA: eliminar automáticamente filas congeladas (>=3 días con mismo base/actual)
    dias_combinados, n_purgadas = purgar_congeladas_historico(dias_combinados, min_reps=3)
    hubo_cambios_json = n_purgadas > 0

    if datos_hoy:
        limpios = []
        for item in datos_hoy:
            nom = normalizar_simbolo(item.get("simbolo") or item.get("nombre") or "")
            # FIX SPOT_PURO: doble validación antes de guardar el día
            if not nom or not es_spot_puro(nom):
                continue
            try:
                pct_v = float(item.get("pct_24h") if item.get("pct_24h") is not None else item.get("pct", 0))
                act_v = float(item.get("precio") if item.get("precio") is not None else item.get("actual", 0))
                base_v = float(item.get("base") or (act_v / (1.0 + pct_v / 100.0) if (1.0 + pct_v / 100.0) != 0 else act_v))
            except Exception:
                continue
            limpios.append({
                "nombre": nom,
                "base": base_v,
                "actual": act_v,
                "pct": round(pct_v, 4),
            })
        # FIX CONGELADAS: descartar tickers idénticos repetidos >=2 días previos
        limpios = filtrar_congeladas(limpios, dias_combinados, fecha_hoy_str)
        if limpios:
            limpios.sort(key=lambda x: x["pct"], reverse=True)
            dias_combinados[fecha_hoy_str] = limpios[:20]
            hubo_cambios_json = True

    if hubo_cambios_json:
        guardar_json(HISTORIAL_GANADORAS_FILE, dias_combinados, hacer_backup=True)

    poblar_hoja_diciembre_2026(wb["DICIEMBRE 2026"], dias_combinados, ahora_dt)

    radar_excel_actual = leer_detalle_operaciones_desde_wb(wb)
    radar_semilla_backup = cargar_semilla_backup_excel()
    radar_hist = fusionar_y_deduplicar_radar([radar_excel_actual, radar_semilla_backup])
    radar_hist = sincronizar_radar_con_pre_explosion(radar_hist)

    recalcular_hojas_analiticas(wb, dias_combinados, radar_hist, ahora_dt)
    autopsia_cache = actualizar_autopsia_viva(wb, datos_hoy, fecha_hoy_str)
    actualizar_vinetas_continuas(wb, dias_combinados, radar_hist, autopsia_cache)
    actualizar_cruce_cazador_diario(wb, dias_combinados, radar_hist, fecha_hoy_str)

    if os.path.exists(EXCEL_UNIFICADO_FILE):
        bk_path = crear_backup_archivo(EXCEL_UNIFICADO_FILE)
        if bk_path:
            print(f"[BACKUP] Respaldo previo creado: {bk_path}")

    dir_xlsx = os.path.dirname(os.path.abspath(EXCEL_UNIFICADO_FILE)) or "."
    fd, tmp_xlsx = tempfile.mkstemp(prefix=".tmp_", suffix=".xlsx", dir=dir_xlsx)
    os.close(fd)
    try:
        wb.save(tmp_xlsx)
        os.replace(tmp_xlsx, EXCEL_UNIFICADO_FILE)
    except Exception:
        if os.path.exists(tmp_xlsx):
            os.remove(tmp_xlsx)
        raise

    print(f"[OK] Archivo unificado actualizado: {EXCEL_UNIFICADO_FILE} ({len(dias_combinados)} días)")

    conteo_spot = {}
    for _, lista in dias_combinados.items():
        for it in lista:
            m = normalizar_simbolo(it.get("nombre", ""))
            if m and es_spot_puro(m):
                conteo_spot[m] = conteo_spot.get(m, 0) + 1

    lideres_spot = [k for k, v in sorted(conteo_spot.items(), key=lambda x: (-x[1], x[0])) if v >= 2][:6]
    if not lideres_spot:
        lideres_spot = [k for k, _ in sorted(conteo_spot.items(), key=lambda x: (-x[1], x[0]))[:6]]

    ws_param = wb["PARAMETROS_RADAR"]
    aciertos_txt = "0"
    prom_txt = "0.0 días"
    med_txt = "0.0 días"
    p75_txt = "0.0 días"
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

    demora_txt = f"prom {prom_txt} / mediana {med_txt} / P75 {p75_txt}"

    resumen_meta = {
        "dias_auditados": len(dias_combinados),
        "lideres_spot": lideres_spot,
        "aciertos": aciertos_txt,
        "demora": demora_txt,
    }
    return EXCEL_UNIFICADO_FILE, resumen_meta


def generar_grafico_top10(datos_hoy: list, hora_art_str: str) -> str:
    """Genera gráfico horizontal oscuro TOP 10 MONEDAS GANADORAS (24H) • ESPEJO BINANCE SPOT."""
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

    y_pos = range(len(labels))
    barras = ax.barh(y_pos, pcts, height=0.52, color="#00d26a", edgecolor="none")

    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, color="#58a6ff", fontsize=9.5, fontweight="bold")
    ax.tick_params(axis="x", colors="#9fb3c8", labelsize=8.5)

    max_val = max(pcts) if pcts else 10.0
    ax.set_xlim(0, max(30.0, max_val * 1.18))
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#274059")
    ax.spines["bottom"].set_color("#274059")
    ax.xaxis.grid(True, linestyle="--", alpha=0.22, color="#6c8aa6")
    ax.set_axisbelow(True)

    for bar, val in zip(barras, pcts):
        ax.text(
            val + (ax.get_xlim()[1] * 0.015),
            bar.get_y() + bar.get_height() / 2.0,
            f"+{val:.1f}%",
            va="center",
            ha="left",
            color="#ffffff",
            fontsize=9.5,
            fontweight="bold",
        )

    ax.text(
        0.0, 1.08,
        "TOP 10 MONEDAS GANADORAS (24H) • ESPEJO BINANCE SPOT",
        transform=ax.transAxes,
        color="#39e58c",
        fontsize=10.5,
        fontweight="bold",
    )
    ax.text(
        0.0, 1.03,
        f"Lectura en vivo: {hora_art_str} | Spot USDT Activo",
        transform=ax.transAxes,
        color="#9fb3c8",
        fontsize=8.2,
    )

    plt.subplots_adjust(left=0.14, right=0.95, top=0.86, bottom=0.10)
    plt.savefig(DASHBOARD_GANADORAS_IMG, facecolor=bg_color)
    plt.close(fig)
    return DASHBOARD_GANADORAS_IMG


def enviar_telegram_mensaje(texto: str, topic_id: str = "", max_retries: int = 3):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print("[INFO] Telegram no configurado; omitiendo envío de texto.")
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if topic_id:
        try:
            payload["message_thread_id"] = int(topic_id)
        except Exception:
            pass
    for intento in range(1, max_retries + 1):
        try:
            r = requests.post(url, json=payload, timeout=15)
            if r.status_code == 429 and intento < max_retries:
                wait_s = int(r.json().get("parameters", {}).get("retry_after", 5)) + 1
                time.sleep(wait_s)
                continue
            if not r.ok:
                print(f"[WARN] Telegram sendMessage status={r.status_code}: {r.text}")
            return
        except Exception as e:
            if intento < max_retries:
                time.sleep(3)
                continue
            print(f"[WARN] Error enviando mensaje a Telegram: {e}")


def enviar_telegram_foto(ruta_imagen: str, caption: str = "", topic_id: str = "", max_retries: int = 3):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not ruta_imagen or not os.path.exists(ruta_imagen):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendPhoto"
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000]}
    if topic_id:
        try:
            data["message_thread_id"] = int(topic_id)
        except Exception:
            pass
    for intento in range(1, max_retries + 1):
        try:
            with open(ruta_imagen, "rb") as f:
                r = requests.post(url, data=data, files={"photo": f}, timeout=25)
            if r.status_code == 429 and intento < max_retries:
                wait_s = int(r.json().get("parameters", {}).get("retry_after", 5)) + 1
                time.sleep(wait_s)
                continue
            if not r.ok:
                print(f"[WARN] Telegram sendPhoto status={r.status_code}: {r.text}")
            return
        except Exception as e:
            if intento < max_retries:
                time.sleep(3)
                continue
            print(f"[WARN] Error enviando foto a Telegram: {e}")


def enviar_telegram_documento(ruta_archivo: str, caption: str = "", topic_id: str = "", max_retries: int = 3):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not os.path.exists(ruta_archivo):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1000]}
    if topic_id:
        try:
            data["message_thread_id"] = int(topic_id)
        except Exception:
            pass
    for intento in range(1, max_retries + 1):
        try:
            with open(ruta_archivo, "rb") as f:
                r = requests.post(url, data=data, files={"document": f}, timeout=30)
            if r.status_code == 429 and intento < max_retries:
                wait_s = int(r.json().get("parameters", {}).get("retry_after", 5)) + 1
                time.sleep(wait_s)
                continue
            if not r.ok:
                print(f"[WARN] Telegram sendDocument status={r.status_code}: {r.text}")
            return
        except Exception as e:
            if intento < max_retries:
                time.sleep(3)
                continue
            print(f"[WARN] Error enviando documento a Telegram: {e}")


def ejecutar_etapa_3_auditoria_verde(datos_hoy: list = None, fecha_hoy_str: str = None) -> str:
    ruta, _ = generar_excel_auditoria(datos_hoy=datos_hoy, fecha_hoy_str=fecha_hoy_str)
    return ruta


def main():
    ahora_dt = ahora_art()
    fecha_hoy_str = ahora_dt.strftime("%Y-%m-%d")
    hora_art_str = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    hora_corta_art = ahora_dt.strftime("%Y-%m-%d %H:%M ART")
    print(f"=== Inicio bot_ganadoras (Unificado + Blindaje + Autopsia Viva + Cruce Cazador) — {hora_art_str} ===")

    datos_hoy = []
    try:
        tickers = obtener_tickers_binance()
        ganadoras = [
            v for v in tickers.values()
            if es_spot_puro(v["simbolo"])
            and v["pct_24h"] >= UMBRAL_GANADORA_PCT
            and v["volumen_usdt"] >= 100_000
        ]
        ganadoras.sort(key=lambda x: x["pct_24h"], reverse=True)
        datos_hoy = ganadoras[:20]
    except Exception as e:
        print(f"[WARN] No se pudieron consultar tickers en vivo ({e}). Se conserva historial previo.")

    ruta_excel, resumen_meta = generar_excel_auditoria(datos_hoy=datos_hoy, fecha_hoy_str=fecha_hoy_str)
    topic_destino = TOPIC_ID_GANADORAS or TOPIC_ID_CENTRAL

    debe_enviar_excel = (
        ENVIAR_EXCEL_SIEMPRE in ("1", "true", "yes", "si")
        or (ahora_dt.weekday() == 6)
        or (FORZAR_SEMANAL in ("1", "true", "yes", "si"))
    )
    if debe_enviar_excel and os.path.exists(ruta_excel):
        caption_excel = (
            f"Planilla Unificada Actualizada ({hora_corta_art}): "
            f"{EXCEL_UNIFICADO_FILE} • NOVIEMBRE 2026 + DICIEMBRE 2026 + Comparativa + Asistente IA + "
            f"Cruce Pre-Explosión + Autopsia Viva + Cruce Diario Cazador Táctico."
        )
        enviar_telegram_documento(ruta_excel, caption=caption_excel, topic_id=topic_destino)
        time.sleep(0.6)

    if datos_hoy:
        img_path = generar_grafico_top10(datos_hoy, hora_art_str)
        if img_path and os.path.exists(img_path):
            enviar_telegram_foto(img_path, topic_id=topic_destino)
            time.sleep(0.5)

        lideres_str = ", ".join(resumen_meta.get("lideres_spot", []))
        encabezado = (
            f"🏆 <b>ETAPA 3 • MONEDAS GANADORAS (24H)</b>\n"
            f"📅 {hora_art_str}\n"
            f"📊 Base acumulada: {resumen_meta.get('dias_auditados', 0)} días registrados\n\n"
            f"💡 Mes con {resumen_meta.get('dias_auditados', 0)} días auditados. "
            f"Líderes reincidentes Spot: {lideres_str}. "
            f"Conversión Radar->Ganadora: {resumen_meta.get('aciertos', '0')} aciertos "
            f"(demora aciertos: {resumen_meta.get('demora', 'prom 0.0d / mediana 0.0d / P75 0.0d')}).\n"
            f"🔁 <b>Líderes reincidentes:</b> {lideres_str}"
        )
        enviar_telegram_mensaje(encabezado, topic_id=topic_destino)
        time.sleep(0.4)

        medallas = {1: "🥇", 2: "🥈", 3: "🥉"}
        for idx, item in enumerate(datos_hoy[:10], 1):
            sim = item["simbolo"]
            pct_v = item["pct_24h"]
            precio_s = fmt_precio(item["precio"])
            vol_s = fmt_vol(item.get("volumen_usdt", 0))
            prefix = medallas.get(idx, f"#{idx}")
            url_ia = f"{DASHBOARD_BASE_URL}/?coin={sim}&price={item['precio']}&change={pct_v:.2f}"
            url_tr = f"https://www.binance.com/es/trade/{sim}_USDT?type=spot"
            ficha = (
                f"{prefix} <b>{sim}</b> (+{pct_v:.2f}%) | ${precio_s} | Vol: {vol_s}\n"
                f"└ 📊 <a href=\"{url_ia}\">Resumen IA</a> | 🔶 <a href=\"{url_tr}\">Tradear</a>"
            )
            enviar_telegram_mensaje(ficha, topic_id=topic_destino)
            time.sleep(0.4)


if __name__ == "__main__":
    main()
