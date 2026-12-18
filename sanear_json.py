from datetime import datetime, timedelta, timezone
import json
from pathlib import Path

# Zona horaria ART (UTC-3)
ART = timezone(timedelta(hours=-3))

# Lista negra de pares ya sin actividad / delisted si siguen reapareciendo
BLACKLIST_CONGELADAS = {
    "BAKE", "BNX", "ELF", "EOS", "EPIC", "ERN",
    "FTM", "HIFI", "LIT", "LOKA", "QUICK"
}

def parse_ultima_vista(ts_str: str | None) -> datetime | None:
    """Convierte '2026-12-18 09:47:15 ART' a datetime con zona horaria."""
    if not ts_str or not isinstance(ts_str, str):
        return None
    limpio = ts_str.replace(" ART", "").strip()
    try:
        dt = datetime.strptime(limpio, "%Y-%m-%d %H:%M:%S")
        return dt.replace(tzinfo=ART)
    except ValueError:
        return None

def es_placeholder_5m(item: dict) -> bool:
    """Detecta valores por defecto camuflados con dato_5m_valido=True."""
    vol = item.get("vol_5m_mult")
    taker = item.get("taker_buy_pct")
    bb1h = item.get("bb_1h")

    if vol is None or taker is None:
        return True

    # Firma típica de fallback/placeholder
    if vol == 1.0 and taker == 50.0 and (bb1h is None or bb1h == 0.0):
        return True

    return False

def detectar_anomalia(item: dict) -> str | None:
    """Marca ruido estadístico para no disparar alertas falsas."""
    bb1h = item.get("bb_1h")
    vol = item.get("vol_5m_mult")
    taker = item.get("taker_buy_pct")
    chg24 = item.get("cambio_24h_pct", item.get("var_24h_pct", None))

    # Outlier de bandas de Bollinger (ej. COS con bb_1h: 92.71)
    if isinstance(bb1h, (int, float)) and bb1h > 25:
        return f"outlier_bb1h:{bb1h}"

    # Falso positivo de liquidez mínima (ej. FIDA: 100% taker buy, 0% en 24h)
    if (
        isinstance(vol, (int, float)) and vol >= 5
        and taker == 100.0
        and chg24 == 0.0
    ):
        return "falso_positivo_baja_liquidez"

    # Pico extremo neutro (ej. MOVE 179x / STEEM 108x al 50% taker)
    if (
        isinstance(vol, (int, float)) and vol >= 25
        and isinstance(taker, (int, float)) and 48.0 <= taker <= 52.0
    ):
        return "pico_extremo_neutro"

    # Volumen alto claramente vendedor / distribución (ej. SAPIEN, DEXE)
    if (
        isinstance(vol, (int, float)) and vol >= 10
        and isinstance(taker, (int, float)) and taker <= 35.0
    ):
        return "presion_vendedora"

    return None

def sanear_monedas(
    monedas: list[dict],
    max_antiguedad_horas: int = 24,
    ahora_art: datetime | None = None
) -> tuple[list[dict], dict]:
    """
    Limpia el listado de monedas y devuelve (lista_limpia, reporte).
    """
    ahora = ahora_art or datetime.now(ART)
    limite = ahora - timedelta(hours=max_antiguedad_horas)

    limpias = []
    stats = {
        "total_entrada": len(monedas),
        "purgadas_congeladas": 0,
        "placeholders_corregidos": 0,
        "anomalias_marcadas": 0,
        "total_salida": 0,
    }

    for m in monedas:
        sym = str(m.get("symbol") or m.get("moneda") or "").upper().replace("USDT", "")

        # 1. Purgar congeladas por timestamp o blacklist
        dt_vista = parse_ultima_vista(m.get("ultima_vista_art"))
        if sym in BLACKLIST_CONGELADAS or (dt_vista is not None and dt_vista < limite):
            stats["purgadas_congeladas"] += 1
            continue

        # 2. Corregir falsos dato_5m_valido: true
        if es_placeholder_5m(m):
            if m.get("dato_5m_valido") is True:
                stats["placeholders_corregidos"] += 1
            m["dato_5m_valido"] = False
            m["motivo_dato_invalido"] = "placeholder_o_nulo"

        # 3. Marcar anomalías sin borrar la moneda (para mantener historial)
        anomalia = detectar_anomalia(m)
        m["anomalia_detectada"] = anomalia
        if anomalia:
            stats["anomalias_marcadas"] += 1

        limpias.append(m)

    stats["total_salida"] = len(limpias)
    return limpias, stats

def sanear_archivo_json(ruta_json: str | Path, max_antiguedad_horas: int = 24) -> dict:
    """Lee, sanea y sobrescribe el JSON de forma segura."""
    path = Path(ruta_json)
    data = json.loads(path.read_text(encoding="utf-8"))

    # Soporta tanto lista directa como dict con clave 'monedas' / 'items' / 'data'
    if isinstance(data, list):
        limpias, stats = sanear_monedas(data, max_antiguedad_horas)
        data_out = limpias
    else:
        clave = next((k for k in ("monedas", "items", "data", "activos") if isinstance(data.get(k), list)), None)
        if not clave:
            raise ValueError(f"No se encontró la lista de monedas en {path.name}")
        limpias, stats = sanear_monedas(data[clave], max_antiguedad_horas)
        data[clave] = limpias
        data["total_monedas"] = len(limpias)
        data["reporte_saneamiento"] = stats
        data_out = data

    # Escritura atómica para evitar JSON corrupto si se corta el job
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data_out, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)

    return stats
