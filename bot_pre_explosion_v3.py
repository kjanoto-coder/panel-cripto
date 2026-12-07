import os
import json
import logging
import time
import urllib.request
import urllib.parse
from urllib.error import HTTPError
from datetime import datetime, timezone
from typing import Dict, Any, List, Optional
from urllib.parse import quote

# ==============================================================================
# CONFIGURACIÓN CENTRALIZADA (Variables de entorno / Valores por defecto)
# ==============================================================================
BINANCE_BASE_URL = os.getenv("BINANCE_BASE_URL", "https://api.binance.com").strip()
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash").strip()

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
TELEGRAM_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "").strip()
TELEGRAM_TOPIC_ALERTAS_CRIPTO = os.getenv("TELEGRAM_TOPIC_ALERTAS_CRIPTO", "").strip()

DASHBOARD_BASE_URL = os.getenv(
    "DASHBOARD_BASE_URL",
    "https://gregarious-frangollo-0346c5.netlify.app/"
).strip()

WATCHLIST_DEFAULT = [
    "LUNCUSDT", "HMSTRUSDT", "ONDOUSDT", "STOUSDT", "TOWNSUSDT",
    "ACEUSDT", "NEIROUSDT", "PUMPUSDT", "ZAMAUSDT", "COSUSDT", "TUTUSDT"
]

TIMEFRAMES = ["15m", "1h", "4h", "1d"]

# Umbrales y parámetros técnicos
RSI_OVERSOLD = float(os.getenv("RSI_OVERSOLD", "32.0"))
RSI_OVERBOUGHT = float(os.getenv("RSI_OVERBOUGHT", "72.0"))
SURGE_24H_THRESHOLD = float(os.getenv("SURGE_24H_THRESHOLD", "20.0"))
VOLUME_SPIKE_RATIO = float(os.getenv("VOLUME_SPIKE_RATIO", "2.2"))
ORDERBOOK_WALL_MULTIPLIER = float(os.getenv("ORDERBOOK_WALL_MULTIPLIER", "4.0"))

AUDIT_EXCEL_PATH = os.getenv("AUDIT_EXCEL_PATH", "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v3.xlsx")
STATE_JSON_PATH = os.getenv("STATE_JSON_PATH", "estado_alertas_cripto.json")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)
logger = logging.getLogger("BotPreExplosion")


# ==============================================================================
# CÁLCULOS MATEMÁTICOS E INDICADORES TÉCNICOS
# ==============================================================================
def sma(values: List[float], period: int) -> Optional[float]:
    if len(values) < period or period <= 0:
        return None
    window = values[-period:]
    return sum(window) / period


def ema_series(values: List[float], period: int) -> List[Optional[float]]:
    if not values or period <= 0:
        return []
    k = 2.0 / (period + 1.0)
    result: List[Optional[float]] = []
    if len(values) < period:
        return [None] * len(values)
    seed = sum(values[:period]) / period
    result.extend([None] * (period - 1))
    result.append(seed)
    prev = seed
    for price in values[period:]:
        curr = (price - prev) * k + prev
        result.append(curr)
        prev = curr
    return result


def ema_latest(values: List[float], period: int) -> Optional[float]:
    series = ema_series(values, period)
    return series[-1] if series else None


def rsi_latest(closes: List[float], period: int = 14) -> Optional[float]:
    if len(closes) <= period:
        return None
    gains: List[float] = []
    losses: List[float] = []
    for i in range(1, len(closes)):
        diff = closes[i] - closes[i - 1]
        gains.append(max(diff, 0.0))
        losses.append(max(-diff, 0.0))

    avg_gain = sum(gains[:period]) / period
    avg_loss = sum(losses[:period]) / period

    for i in range(period, len(gains)):
        avg_gain = (avg_gain * (period - 1) + gains[i]) / period
        avg_loss = (avg_loss * (period - 1) + losses[i]) / period

    if avg_loss == 0.0:
        return 100.0 if avg_gain > 0 else 50.0
    rs = avg_gain / avg_loss
    return 100.0 - (100.0 / (1.0 + rs))


def macd_latest(closes: List[float], fast: int = 12, slow: int = 26, signal: int = 9) -> Dict[str, Optional[float]]:
    if len(closes) < slow + signal:
        return {"macd": None, "signal": None, "histogram": None}
    ema_fast = ema_series(closes, fast)
    ema_slow = ema_series(closes, slow)
    macd_line: List[float] = []
    for f_val, s_val in zip(ema_fast, ema_slow):
        if f_val is not None and s_val is not None:
            macd_line.append(f_val - s_val)
    if len(macd_line) < signal:
        return {"macd": None, "signal": None, "histogram": None}
    sig_series = ema_series(macd_line, signal)
    curr_macd = macd_line[-1]
    curr_sig = sig_series[-1]
    hist = (curr_macd - curr_sig) if (curr_macd is not None and curr_sig is not None) else None
    return {
        "macd": curr_macd,
        "signal": curr_sig,
        "histogram": hist
    }


def supertrend_latest(highs: List[float], lows: List[float], closes: List[float], period: int = 10, multiplier: float = 3.0) -> Optional[str]:
    n = len(closes)
    if n < period + 1 or not (len(highs) == len(lows) == n):
        return None
    trs: List[float] = []
    for i in range(1, n):
        hl = highs[i] - lows[i]
        hc = abs(highs[i] - closes[i - 1])
        lc = abs(lows[i] - closes[i - 1])
        trs.append(max(hl, hc, lc))
    if len(trs) < period:
        return None
    atr = sum(trs[-period:]) / period
    hl2 = (highs[-1] + lows[-1]) / 2.0
    upper_band = hl2 + multiplier * atr
    lower_band = hl2 - multiplier * atr
    if closes[-1] > upper_band:
        return "ALCISTA"
    if closes[-1] < lower_band:
        return "BAJISTA"
    return "ALCISTA" if closes[-1] >= hl2 else "BAJISTA"


def analizar_libro_ordenes(orderbook: Dict[str, Any], current_price: float) -> Dict[str, Any]:
    bids = orderbook.get("bids", [])
    asks = orderbook.get("asks", [])

    bid_qtys = [float(b[1]) for b in bids if len(b) >= 2]
    ask_qtys = [float(a[1]) for a in asks if len(a) >= 2]

    avg_bid = (sum(bid_qtys) / len(bid_qtys)) if bid_qtys else 0.0
    avg_ask = (sum(ask_qtys) / len(ask_qtys)) if ask_qtys else 0.0

    muro_soporte = None
    for b in bids:
        if len(b) >= 2:
            p, q = float(b[0]), float(b[1])
            if avg_bid > 0 and q >= avg_bid * ORDERBOOK_WALL_MULTIPLIER:
                muro_soporte = {"precio": p, "cantidad": q, "ratio_promedio": round(q / avg_bid, 2)}
                break

    muro_resistencia = None
    for a in asks:
        if len(a) >= 2:
            p, q = float(a[0]), float(a[1])
            if avg_ask > 0 and q >= avg_ask * ORDERBOOK_WALL_MULTIPLIER:
                muro_resistencia = {"precio": p, "cantidad": q, "ratio_promedio": round(q / avg_ask, 2)}
                break

    total_bid_vol = sum(bid_qtys[:20])
    total_ask_vol = sum(ask_qtys[:20])
    imbalance = (total_bid_vol / total_ask_vol) if total_ask_vol > 0 else 1.0

    return {
        "muro_soporte": muro_soporte,
        "muro_resistencia": muro_resistencia,
        "imbalance_bid_ask": round(imbalance, 2),
        "precio_referencia": current_price
    }


def calcular_niveles_escalonados(precio_actual: float, soporte_cercano: Optional[float] = None) -> List[Dict[str, Any]]:
    base = soporte_cercano if (soporte_cercano and 0 < soporte_cercano < precio_actual) else precio_actual
    descuentos = [0.02, 0.05, 0.09, 0.14]
    pesos = [0.20, 0.25, 0.25, 0.30]
    niveles = []
    for idx, (disc, peso) in enumerate(zip(descuentos, pesos), start=1):
        precio_cebo = base * (1.0 - disc)
        niveles.append({
            "tramo": f"Cebo {idx}",
            "precio_limite": precio_cebo,
            "descuento_pct": round(disc * 100.0, 1),
            "asignacion_pct": int(peso * 100)
        })
    return niveles


# ==============================================================================
# CONSTRUCCIÓN DE URL DE DASHBOARD ("BOT PRE-EXPLOSIÓN")
# ==============================================================================
def construir_url_dashboard(symbol: str, price: float, change_24h: float) -> str:
    coin = symbol.replace("USDT", "") if symbol.endswith("USDT") else symbol
    base = DASHBOARD_BASE_URL if DASHBOARD_BASE_URL.endswith("/") else f"{DASHBOARD_BASE_URL}/"
    return f"{base}?coin={quote(coin)}&price={price}&change={change_24h}"


# ==============================================================================
# CLIENTE DE MERCADO (BINANCE SPOT REST CON RESPALDO MULTI-ENDPOINT)
# ==============================================================================
class BinanceSpotClient:
    def __init__(self, base_url: str = BINANCE_BASE_URL, retries: int = 2, backoff: float = 0.8):
        endpoints = [
            base_url.strip().rstrip("/"),
            "https://data-api.binance.vision",
            "https://api1.binance.com",
            "https://api2.binance.com",
            "https://api3.binance.com",
        ]
        self.endpoints: List[str] = []
        for ep in endpoints:
            if ep and ep not in self.endpoints:
                self.endpoints.append(ep)
        self.retries = retries
        self.backoff = backoff

    def _get_json(self, path: str, params: Optional[Dict[str, Any]] = None) -> Any:
        query = f"?{urllib.parse.urlencode(params)}" if params else ""
        last_exc: Optional[Exception] = None

        for ep in self.endpoints:
            url = f"{ep}{path}{query}"
            for attempt in range(1, self.retries + 1):
                try:
                    req = urllib.request.Request(
                        url,
                        headers={
                            "User-Agent": "BotPreExplosion/3.0",
                            "Accept": "application/json",
                        },
                    )
                    with urllib.request.urlopen(req, timeout=15) as resp:
                        return json.loads(resp.read().decode("utf-8"))
                except HTTPError as exc:
                    last_exc = exc
                    if exc.code in (451, 403):
                        break
                    if attempt < self.retries:
                        sleep_s = self.backoff * attempt * (2.0 if exc.code == 429 else 1.0)
                        time.sleep(sleep_s)
                except Exception as exc:
                    last_exc = exc
                    if attempt < self.retries:
                        time.sleep(self.backoff * attempt)

        assert last_exc is not None
        raise last_exc

    def get_ticker_24h(self, symbol: str) -> Dict[str, Any]:
        return self._get_json("/api/v3/ticker/24hr", {"symbol": symbol})

    def get_klines(self, symbol: str, interval: str, limit: int = 120) -> List[List[Any]]:
        return self._get_json("/api/v3/klines", {"symbol": symbol, "interval": interval, "limit": limit})

    def get_orderbook(self, symbol: str, limit: int = 50) -> Dict[str, Any]:
        return self._get_json("/api/v3/depth", {"symbol": symbol, "limit": limit})


# ==============================================================================
# ANÁLISIS MULTI-TIMEFRAME Y DETECCIÓN DE SEÑALES
# ==============================================================================
def analizar_simbolo(client: BinanceSpotClient, symbol: str, timeframes: List[str] = TIMEFRAMES) -> Dict[str, Any]:
    ticker = client.get_ticker_24h(symbol)
    precio_actual = float(ticker["lastPrice"])
    cambio_24h = float(ticker["priceChangePercent"])
    volumen_24h = float(ticker["quoteVolume"])

    tf_data: Dict[str, Dict[str, Any]] = {}
    for tf in timeframes:
        klines = client.get_klines(symbol, tf, limit=120)
        closes = [float(k[4]) for k in klines]
        highs = [float(k[2]) for k in klines]
        lows = [float(k[3]) for k in klines]
        volumes = [float(k[5]) for k in klines]

        avg_vol = (sum(volumes[:-1]) / len(volumes[:-1])) if len(volumes) > 1 else 0.0
        curr_vol = volumes[-1] if volumes else 0.0
        vol_ratio = (curr_vol / avg_vol) if avg_vol > 0 else 1.0

        tf_data[tf] = {
            "ma7": sma(closes, 7),
            "ma25": sma(closes, 25),
            "ma99": sma(closes, 99),
            "ema25": ema_latest(closes, 25),
            "rsi14": rsi_latest(closes, 14),
            "macd": macd_latest(closes),
            "supertrend": supertrend_latest(highs, lows, closes),
            "vol_ratio": round(vol_ratio, 2),
            "ultimo_cierre": closes[-1] if closes else precio_actual
        }

    orderbook = client.get_orderbook(symbol, limit=50)
    libro_resumen = analizar_libro_ordenes(orderbook, precio_actual)

    soporte_ref = None
    if libro_resumen["muro_soporte"]:
        soporte_ref = libro_resumen["muro_soporte"]["precio"]
    elif tf_data.get("4h", {}).get("ma25"):
        soporte_ref = min(precio_actual, tf_data["4h"]["ma25"])

    cebos = calcular_niveles_escalonados(precio_actual, soporte_ref)
    dashboard_url = construir_url_dashboard(symbol, precio_actual, cambio_24h)

    rsi_1h = tf_data.get("1h", {}).get("rsi14")
    vol_ratio_1h = tf_data.get("1h", {}).get("vol_ratio", 1.0)
    st_4h = tf_data.get("4h", {}).get("supertrend")

    tipo_alerta = "MONITOREO"
    if abs(cambio_24h) >= SURGE_24H_THRESHOLD:
        tipo_alerta = "IMPULSO_24H_20PCT+"
    elif rsi_1h is not None and rsi_1h <= RSI_OVERSOLD and vol_ratio_1h >= 1.5:
        tipo_alerta = "SOBREVENTA_REBOTE_POTENCIAL"
    elif vol_ratio_1h >= VOLUME_SPIKE_RATIO and st_4h == "ALCISTA":
        tipo_alerta = "PRE_EXPLOSION_VOLUMEN"

    return {
        "timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "symbol": symbol,
        "coin": symbol.replace("USDT", ""),
        "precio": precio_actual,
        "cambio_24h_pct": cambio_24h,
        "volumen_24h_usdt": volumen_24h,
        "tipo_alerta": tipo_alerta,
        "timeframes": tf_data,
        "libro_ordenes": libro_resumen,
        "cebos_limit": cebos,
        "dashboard_url": dashboard_url
    }


# ==============================================================================
# RESUMEN CON GEMINI API (AUTODETECCIÓN DE MODELO DISPONIBLE + CACHÉ)
# ==============================================================================
_GEMINI_RESOLVED_ENDPOINT: Optional[str] = None
_GEMINI_DISABLED_FOR_RUN: bool = False


def _descubrir_endpoint_gemini() -> Optional[str]:
    global _GEMINI_RESOLVED_ENDPOINT, _GEMINI_DISABLED_FOR_RUN
    if _GEMINI_DISABLED_FOR_RUN:
        return None
    if _GEMINI_RESOLVED_ENDPOINT:
        return _GEMINI_RESOLVED_ENDPOINT
    if not GEMINI_API_KEY:
        _GEMINI_DISABLED_FOR_RUN = True
        return None

    modelos_disponibles: List[str] = []
    for api_ver in ("v1beta", "v1"):
        list_url = f"https://generativelanguage.googleapis.com/{api_ver}/models?key={quote(GEMINI_API_KEY)}"
        try:
            req = urllib.request.Request(list_url, headers={"Accept": "application/json"})
            with urllib.request.urlopen(req, timeout=10) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                for m in data.get("models", []):
                    methods = m.get("supportedGenerationMethods", [])
                    name = m.get("name", "")
                    if "generateContent" in methods and name.startswith("models/"):
                        modelos_disponibles.append(f"{api_ver}/{name}")
            if modelos_disponibles:
                break
        except Exception:
            continue

    preferidos = [
        GEMINI_MODEL.replace("models/", "").strip(),
        "gemini-2.5-flash",
        "gemini-2.5-flash-lite",
        "gemini-3-flash-preview",
        "gemini-2.0-flash",
    ]

    if modelos_disponibles:
        for pref in preferidos:
            if not pref:
                continue
            for full_ep in modelos_disponibles:
                if full_ep.endswith(f"/{pref}"):
                    _GEMINI_RESOLVED_ENDPOINT = f"https://generativelanguage.googleapis.com/{full_ep}:generateContent"
                    logger.info("Modelo Gemini activo: %s", full_ep)
                    return _GEMINI_RESOLVED_ENDPOINT
        for full_ep in modelos_disponibles:
            if "flash" in full_ep.lower():
                _GEMINI_RESOLVED_ENDPOINT = f"https://generativelanguage.googleapis.com/{full_ep}:generateContent"
                logger.info("Modelo Gemini activo (fallback): %s", full_ep)
                return _GEMINI_RESOLVED_ENDPOINT

    for api_ver in ("v1", "v1beta"):
        for pref in preferidos:
            if pref:
                cand = f"https://generativelanguage.googleapis.com/{api_ver}/models/{pref}:generateContent"
                try:
                    test_payload = {"contents": [{"parts": [{"text": "OK"}]}]}
                    req = urllib.request.Request(
                        f"{cand}?key={quote(GEMINI_API_KEY)}",
                        data=json.dumps(test_payload).encode("utf-8"),
                        headers={"Content-Type": "application/json"},
                        method="POST",
                    )
                    with urllib.request.urlopen(req, timeout=10) as resp:
                        resp.read()
                        _GEMINI_RESOLVED_ENDPOINT = cand
                        logger.info("Modelo Gemini verificado: %s/models/%s", api_ver, pref)
                        return _GEMINI_RESOLVED_ENDPOINT
                except Exception:
                    continue

    _GEMINI_DISABLED_FOR_RUN = True
    logger.info("Gemini sin modelos disponibles para esta clave; se usará lectura técnica local.")
    return None


def generar_lectura_gemini(analisis: Dict[str, Any]) -> str:
    local_fallback = (
        f"Lectura técnica local para {analisis['coin']}: "
        f"alerta {analisis['tipo_alerta']} con variación 24h de {analisis['cambio_24h_pct']:.2f}%."
    )
    endpoint = _descubrir_endpoint_gemini()
    if not endpoint:
        return local_fallback

    prompt = (
        "Actúa como analista cuantitativo spot (sin apalancamiento). "
        "Resume en 2 frases breves y objetivas el estado técnico de este activo "
        "y qué precaución tomar frente a entradas impulsivas:\n"
        f"{json.dumps(analisis, ensure_ascii=False)}"
    )
    payload = {"contents": [{"parts": [{"text": prompt}]}]}
    req = urllib.request.Request(
        f"{endpoint}?key={quote(GEMINI_API_KEY)}",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            candidates = data.get("candidates", [])
            if candidates:
                parts = candidates[0].get("content", {}).get("parts", [])
                if parts and "text" in parts[0]:
                    return parts[0]["text"].strip()
    except Exception as exc:
        logger.warning("Fallo puntual en Gemini (%s); se usa lectura local.", exc)

    return local_fallback


# ==============================================================================
# NOTIFICACIÓN A TELEGRAM (CANAL / TOPIC "BOT PRE-EXPLOSIÓN")
# ==============================================================================
def _resolver_thread_id() -> Optional[int]:
    for raw in (TELEGRAM_TOPIC_ALERTAS_CRIPTO, os.getenv("TOPIC_ID_PRE_EXPLOSION", ""), os.getenv("TELEGRAM_TOPIC_ID", "")):
        val = (raw or "").strip()
        if val:
            try:
                return int(val)
            except ValueError:
                logger.warning("Topic ID no numérico ignorado: %s", val)
    return None


def enviar_alerta_telegram(analisis: Dict[str, Any], lectura_ia: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        logger.info("Telegram no configurado; omitiendo envío para %s", analisis["symbol"])
        return

    tf_1h = analisis["timeframes"].get("1h", {})
    rsi_val = tf_1h.get("rsi14")
    rsi_str = f"{rsi_val:.1f}" if isinstance(rsi_val, (int, float)) else "N/A"
    cebos_txt = "\n".join(
        f"  • {c['tramo']}: {c['precio_limite']:.8f} (-{c['descuento_pct']}%, {c['asignacion_pct']}%)"
        for c in analisis["cebos_limit"]
    )
    mensaje = (
        f"🚨 *BOT PRE-EXPLOSIÓN — {analisis['coin']}/USDT*\n"
        f"• Tipo: `{analisis['tipo_alerta']}`\n"
        f"• Precio: `{analisis['precio']:.8f}` ({analisis['cambio_24h_pct']:+.2f}% 24h)\n"
        f"• RSI 1H: `{rsi_str}` | Vol Ratio 1H: `{tf_1h.get('vol_ratio', 'N/A')}x`\n"
        f"• *Cebos limitados (spot sin apalancamiento):*\n{cebos_txt}\n"
        f"• *Lectura:* {lectura_ia}\n"
        f"• [Abrir Dashboard Bot Pre-Explosión]({analisis['dashboard_url']})"
    )

    body: Dict[str, Any] = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": mensaje,
        "parse_mode": "Markdown",
        "disable_web_page_preview": False
    }
    thread_id = _resolver_thread_id()
    if thread_id is not None:
        body["message_thread_id"] = thread_id

    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    req = urllib.request.Request(
        url,
        data=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST"
    )
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            resp.read()
            logger.info("Alerta enviada a Telegram para %s", analisis["symbol"])
    except Exception as exc:
        logger.error("Error enviando a Telegram para %s: %s", analisis["symbol"], exc)


# ==============================================================================
# AUDITORÍA EN EXCEL (OPENPYXL) Y ESTADO JSON
# ==============================================================================
def guardar_auditoria_excel(resultados: List[Dict[str, Any]], filepath: str = AUDIT_EXCEL_PATH) -> str:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Pre_Explosion"

    headers = [
        "Timestamp UTC", "Par", "Activo", "Tipo Alerta", "Precio",
        "Cambio 24h (%)", "Volumen 24h (USDT)", "RSI 1H", "RSI 4H",
        "Supertrend 4H", "Vol Ratio 1H", "Muro Soporte", "Muro Resistencia",
        "Cebo 1 (-2%)", "Cebo 2 (-5%)", "Dashboard URL"
    ]

    header_fill = PatternFill(start_color="1F2937", end_color="1F2937", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_side = Side(style="thin", color="D1D5DB")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = cell_border

    for r in resultados:
        tf1h = r["timeframes"].get("1h", {})
        tf4h = r["timeframes"].get("4h", {})
        m_sup = r["libro_ordenes"].get("muro_soporte")
        m_res = r["libro_ordenes"].get("muro_resistencia")
        cebos = r.get("cebos_limit", [])

        row = [
            r["timestamp_utc"],
            r["symbol"],
            r["coin"],
            r["tipo_alerta"],
            r["precio"],
            r["cambio_24h_pct"],
            r["volumen_24h_usdt"],
            tf1h.get("rsi14"),
            tf4h.get("rsi14"),
            tf4h.get("supertrend"),
            tf1h.get("vol_ratio"),
            m_sup["precio"] if m_sup else None,
            m_res["precio"] if m_res else None,
            cebos[0]["precio_limite"] if len(cebos) > 0 else None,
            cebos[1]["precio_limite"] if len(cebos) > 1 else None,
            r["dashboard_url"]
        ]
        ws.append(row)

    for row_idx in range(2, len(resultados) + 2):
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=row_idx, column=col_idx)
            c.border = cell_border
            if col_idx in (5, 12, 13, 14, 15) and isinstance(c.value, (int, float)):
                c.number_format = "0.00000000"
            elif col_idx in (6, 8, 9, 11) and isinstance(c.value, (int, float)):
                c.number_format = "0.00"
            elif col_idx == 7 and isinstance(c.value, (int, float)):
                c.number_format = "#,##0.00"

    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 3, 12), 45)

    ws.freeze_panes = "A2"
    wb.save(filepath)
    return filepath


def guardar_estado_json(resultados: List[Dict[str, Any]], filepath: str = STATE_JSON_PATH) -> str:
    payload = {
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "dashboard_base_url": DASHBOARD_BASE_URL,
        "total_activos": len(resultados),
        "activos": resultados
    }
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    return filepath


# ==============================================================================
# EJECUCIÓN PRINCIPAL
# ==============================================================================
def ejecutar_pipeline(watchlist: Optional[List[str]] = None) -> Dict[str, Any]:
    symbols = watchlist or WATCHLIST_DEFAULT
    client = BinanceSpotClient()
    resultados: List[Dict[str, Any]] = []

    for sym in symbols:
        try:
            analisis = analizar_simbolo(client, sym, TIMEFRAMES)
            lectura = generar_lectura_gemini(analisis)
            analisis["lectura_ia"] = lectura
            resultados.append(analisis)

            if analisis["tipo_alerta"] != "MONITOREO":
                enviar_alerta_telegram(analisis, lectura)
            time.sleep(0.35)
        except Exception as exc:
            logger.error("Fallo analizando %s: %s", sym, exc)

    excel_file = guardar_auditoria_excel(resultados, AUDIT_EXCEL_PATH)
    json_file = guardar_estado_json(resultados, STATE_JSON_PATH)
    return {
        "analizados": len(resultados),
        "excel": excel_file,
        "json": json_file,
        "muestra": resultados[:2]
    }


if __name__ == "__main__":
    resumen = ejecutar_pipeline()
    print(json.dumps({
        "analizados": resumen["analizados"],
        "excel": resumen["excel"],
        "json": resumen["json"]
    }, indent=2, ensure_ascii=False))
