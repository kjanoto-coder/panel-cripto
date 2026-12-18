from datetime import datetime, timedelta, timezone
import json
from pathlib import Path
import sys

# Zona horaria ART (UTC-3)
ART = timezone(timedelta(hours=-3))

# Pares congelados / sin actividad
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

    if vol == 1.0 and taker == 50.0 and (bb1h is None or bb1h == 0.0):
        return True

    return False

def detectar_anomalia(item: dict) -> str | None:
    """Marca ruido estadístico para no disparar alertas falsas."""
    bb1h = item.get("bb_1h")
    vol = item.get("vol_5m_mult")
    taker = item.get("taker_buy_pct")
    chg24 = item.get("cambio_24h_pct", item.get("var_24h_pct", None))

    if isinstance(bb1h, (int, float)) and bb1h > 25:
        return f"outlier_bb1h:{bb1h}"

    if (
        isinstance(vol, (int, float)) and vol >= 5
        and taker == 100.0
        and chg24 == 0.0
    ):
        return "falso_positivo_baja_liquidez"

    if (
        isinstance(vol, (int, float)) and vol >= 25
        and isinstance(taker, (int, float)) and 48.0 <= taker <= 52.0
    ):
        return "pico_extremo_neutro"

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
    """Limpia el listado de monedas y devuelve (lista_limpia, reporte)."""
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
        if not isinstance(m, dict):
            limpias.append(m)
            continue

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

        # 3. Marcar anomalías sin borrar historial
        anomalia = detectar_anomalia(m)
        m["anomalia_detectada"] = anomalia
        if anomalia:
            stats["anomalias_marcadas"] += 1

        limpias.append(m)

    stats["total_salida"] = len(limpias)
    return limpias, stats

def sanear_archivo_json(ruta_json: str | Path, max_antiguedad_horas: int = 24) -> dict | None:
    """Lee, sanea y sobrescribe el JSON de forma atómica."""
    path = Path(ruta_json)
    if not path.exists():
        print(f"[SKIP] No existe: {path.name}")
        return None

    data = json.loads(path.read_text(encoding="utf-8"))

    if isinstance(data, list):
        limpias, stats = sanear_monedas(data, max_antiguedad_horas)
        data_out = limpias
    elif isinstance(data, dict):
        clave = next((k for k in ("monedas", "items", "data", "activos") if isinstance(data.get(k), list)), None)
        if not clave:
            print(f"[SKIP] {path.name} no tiene lista de monedas reconocible.")
            return None
        limpias, stats = sanear_monedas(data[clave], max_antiguedad_horas)
        data[clave] = limpias
        data["total_monedas"] = len(limpias)
        data["reporte_saneamiento"] = stats
        data_out = data
    else:
        print(f"[SKIP] Formato no soportado en {path.name}")
        return None

    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data_out, ensure_ascii=False, indent=2), encoding="utf-8")
    tmp.replace(path)

    print(f"[OK] {path.name} -> {stats}")
    return stats

if __name__ == "__main__":
    archivos = sys.argv[1:] if len(sys.argv) > 1 else [str(p) for p in Path(".").glob("*.json")]
    for archivo in archivos:
        sanear_archivo_json(archivo, max_antiguedad_horas=24)
