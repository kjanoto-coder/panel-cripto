#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Actualizador de PERDEDORAS_BINANCE_MAESTRO-v1_2.xlsx + Alertas Telegram.
1) Actualiza el libro Excel:
   - 0_RESUMEN_LIMPIO (vista limpia estilo Monedas Ganadoras)
   - 0_DASHBOARD_KPI / CHART_DATA
   - 1_TOP10_PERDEDORAS
   - 2_HISTORIAL_PERDEDORAS
   - 3_FAVORITAS_PERDEDORAS
   - 4_CRUCE_GANADORAS_PE
   - 6_REPORTE_DIARIO_FAV (ranking diario + bitácora acumulable por fecha)
2) Envía a Telegram (tópico Monedas perdedoras):
   - Top 10 Perdedoras del día (ordenadas por mayor caída).
   - Tus monedas seguidoras (ordenadas por mayor caída).
   - Archivo Excel actualizado adjunto (opcional vía SEND_EXCEL_TELEGRAM=true).
"""

import os
import re
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Dict, List, Tuple

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import requests

ART_TZ = timezone(timedelta(hours=-3))

EXCEL_FILE = Path(
    os.getenv("MAESTRO_EXCEL_FILE", "PERDEDORAS_BINANCE_MAESTRO-v1_2.xlsx")
)
TOP_MKT_LOSERS = int(os.getenv("TOP_MKT_LOSERS", "10"))
MIN_VOL_MKT_LOSERS = float(os.getenv("MIN_VOL_MKT_LOSERS", "1000000"))

TELEGRAM_BOT_TOKEN = (
    os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or ""
).strip()
TELEGRAM_CHAT_ID = (
    os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "-1003937091631"
).strip()
_raw_topic = os.getenv("TOPIC_ID_PERDEDORAS", "14669").strip()
TOPIC_ID_PERDEDORAS = int(_raw_topic) if _raw_topic.isdigit() else 14669
SEND_EXCEL_TELEGRAM = os.getenv("SEND_EXCEL_TELEGRAM", "true").strip().lower() in (
    "1", "true", "yes", "si", "sí", "on"
)

# Lista editable por variable de entorno (separada por comas)
_DEFAULT_SEGUIDORAS = (
    "LUNC,HMSTR,ONDO,STO,TOWNS,ACE,NEIRO,PUMP,ZAMA,COS,TUT,ADA,RSR,HBAR"
)
SEGUIDORAS = [
    x.strip().upper().replace("USDT", "")
    for x in os.getenv("WATCHLIST_SEGUIDORAS", _DEFAULT_SEGUIDORAS).split(",")
    if x.strip()
]

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD",
    "BRL", "ARS", "TRY", "BUSD", "USD1", "AEUR", "EURI", "USDE", "RLUSD",
    "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
}

BINANCE_ENDPOINTS = [
    "https://data-api.binance.vision",
    "https://api.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api3.binance.com",
]

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
    "Accept": "application/json",
}


def es_par_spot_limpio(symbol: str) -> bool:
    if not symbol.endswith("USDT"):
        return False
    base = symbol[:-4]
    if not base or base in EXCL_BASE or base.endswith("B"):
        return False
    if not re.match(r"^[A-Z0-9]+$", base):
        return False
    return not any(tag in base for tag in ("UP", "DOWN", "BULL", "BEAR"))


def fetch_tickers_24h() -> List[dict]:
    for base in BINANCE_ENDPOINTS:
        try:
            resp = requests.get(
                f"{base}/api/v3/ticker/24hr", headers=HEADERS, timeout=12
            )
            if resp.status_code == 200:
                data = resp.json()
                if isinstance(data, list) and data:
                    return data
        except requests.RequestException:
            continue
    return []


def fmt_precio(p: float) -> str:
    if p < 0.001:
        return f"${p:.6f}"
    if p < 1:
        return f"${p:.5f}"
    return f"${p:,.4f}"


def fmt_excel_precio(p: float) -> str:
    return "$#,##0.000000" if (p or 0) < 0.01 else "$#,##0.0000"


def enviar_telegram(texto: str) -> bool:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print("[WARN] Faltan TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID.")
        return False

    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": TOPIC_ID_PERDEDORAS,
        "text": texto,
        "disable_web_page_preview": True,
    }
    try:
        r = requests.post(url, json=payload, timeout=15)
        if r.status_code == 200:
            print(f"[OK] Mensaje enviado al tópico {TOPIC_ID_PERDEDORAS}.")
            return True
        print(f"[ERROR] Telegram {r.status_code}: {r.text}")
        return False
    except requests.RequestException as exc:
        print(f"[ERROR] Excepción enviando a Telegram: {exc}")
        return False


def enviar_documento_telegram(file_path: Path, caption: str = "") -> bool:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print("[WARN] Faltan TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID para enviar Excel.")
        return False
    if not file_path.is_file():
        print(f"[WARN] No se encontró el archivo Excel para adjuntar: {file_path}")
        return False

    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    data = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": str(TOPIC_ID_PERDEDORAS),
    }
    if caption:
        data["caption"] = caption[:1024]

    try:
        with file_path.open("rb") as fh:
            r = requests.post(
                url,
                data=data,
                files={
                    "document": (
                        file_path.name,
                        fh,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                },
                timeout=30,
            )
        if r.status_code == 200:
            print(f"[OK] Excel {file_path.name} enviado al tópico {TOPIC_ID_PERDEDORAS}.")
            return True
        print(f"[ERROR] Telegram sendDocument {r.status_code}: {r.text}")
        return False
    except requests.RequestException as exc:
        print(f"[ERROR] Excepción enviando Excel a Telegram: {exc}")
        return False


def resolver_ruta_excel(path: Path) -> Path:
    candidatos = [
        path,
        Path(__file__).resolve().parent / path.name,
        Path.cwd() / path.name,
    ]
    for p in candidatos:
        if p.is_file():
            return p
    return path


def asegurar_estructura_libro(wb: openpyxl.Workbook) -> None:
    hdr_fill = PatternFill("solid", fgColor="1B365D")
    sub_fill = PatternFill("solid", fgColor="E8EEF5")
    border = Border(
        left=Side(style="thin", color="D0D7DE"),
        right=Side(style="thin", color="D0D7DE"),
        top=Side(style="thin", color="D0D7DE"),
        bottom=Side(style="thin", color="D0D7DE"),
    )

    specs = {
        "0_DASHBOARD_KPI": (
            "PERDEDORAS BINANCE MAESTRO — PUENTE DE REBOTE Y CRUCE",
            "Archivo aislado de REGISTRO_TRADER_IA_MAESTRO.xlsx y MATRIZ_CENTRAL_MAESTRA.xlsx",
            ["Indicador", "Valor", "Nota Operativa"],
        ),
        "CHART_DATA": (None, None, ["Moneda", "Cambio %"]),
        "1_TOP10_PERDEDORAS": (
            "1. TOP 10 PERDEDORAS (ÚLTIMO CORTE DISPONIBLE)",
            "Excluye estables y pares sintéticos sufijo B",
            [
                "Moneda", "Par", "Fecha", "Hora", "Precio ($)",
                "Cambio (%)", "Días Hist.", "Alertas Neg.", "Peor Caída Hist. (%)",
            ],
        ),
        "2_HISTORIAL_PERDEDORAS": (
            "2. HISTORIAL CONSOLIDADO DE PERDEDORAS (LIMPIO < 0%)",
            "Solo registros negativos reales para evitar falsos positivos de rebote",
            [
                "Moneda", "Par", "Días Perdedora", "Alertas Negativas",
                "Peor Caída (%)", "Cambio Prom. (%)", "Precio Mín. Hist. ($)",
                "Último Precio ($)", "Última Fecha",
            ],
        ),
        "3_FAVORITAS_PERDEDORAS": (
            "3. MONEDAS SEGUIDORAS (WATCHLIST)",
            "Ordenadas por mayor caída actual",
            [
                "Moneda", "Par", "Precio Actual ($)", "Cambio 24h (%)",
                "Días Hist.", "Peor Caída Hist. (%)", "Última Fecha",
            ],
        ),
        "4_CRUCE_GANADORAS_PE": (
            "4. CRUCE CON GANADORAS Y PRE-EXPLOSIÓN",
            "Conexión por ticker para detectar giros desde caída profunda hacia ignición",
            [
                "Moneda", "Par", "Días Perdedora", "Alertas Negativas",
                "Peor Caída (%)", "Última Fecha", "Es Seguidora",
                "En Ganadoras (Ref.)", "En Pre-Explosión (Ref.)", "Estado Cruce",
            ],
        ),
    }

    if wb.sheetnames == ["Sheet"]:
        wb.active.title = "0_DASHBOARD_KPI"

    for name, (title, subtitle, headers) in specs.items():
        ws = wb[name] if name in wb.sheetnames else wb.create_sheet(name)
        if name == "CHART_DATA":
            ws.sheet_state = "hidden"
            if ws.cell(1, 1).value is None:
                ws.cell(1, 1, headers[0])
                ws.cell(1, 2, headers[1])
            continue
        if ws.cell(4, 1).value is None:
            ws.freeze_panes = "A5"
            ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
            t = ws.cell(1, 1, title)
            t.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
            t.fill = hdr_fill
            t.alignment = Alignment(horizontal="left", vertical="center", indent=1)

            ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
            s = ws.cell(2, 1, subtitle)
            s.font = Font(name="Calibri", size=9.5, italic=True, color="1B365D")
            s.fill = sub_fill
            s.alignment = Alignment(horizontal="left", vertical="center", indent=1)

            for j, h in enumerate(headers, 1):
                c = ws.cell(4, j, h)
                c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                c.fill = hdr_fill
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.border = border


def limpiar_filas_desde(ws: openpyxl.worksheet.worksheet.Worksheet, start_row: int = 5) -> None:
    if ws.max_row >= start_row:
        ws.delete_rows(start_row, ws.max_row - start_row + 1)


def reemplazar_formato_condicional_menor_que(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    sqref: str,
    threshold: str,
    fill: PatternFill,
) -> None:
    cf_list = ws.conditional_formatting
    existing_keys = list(cf_list._cf_rules.keys()) if hasattr(cf_list, "_cf_rules") else []
    for key in existing_keys:
        cf_list._cf_rules.pop(key, None)
    cf_list.add(sqref, CellIsRule(operator="lessThan", formula=[threshold], fill=fill))


def leer_historial_existente(ws: openpyxl.worksheet.worksheet.Worksheet) -> Dict[str, dict]:
    data: Dict[str, dict] = {}
    for r in range(5, ws.max_row + 1):
        coin = ws.cell(r, 1).value
        if not coin:
            continue
        coin_s = str(coin).strip().upper()
        par_s = str(ws.cell(r, 2).value or f"{coin_s}USDT").strip().upper()
        dias = int(ws.cell(r, 3).value or 0)
        alertas = int(ws.cell(r, 4).value or 0)
        peor = float(ws.cell(r, 5).value or 0.0)
        prom = float(ws.cell(r, 6).value or 0.0)
        pmin = float(ws.cell(r, 7).value or 0.0)
        pult = float(ws.cell(r, 8).value or 0.0)
        fult = str(ws.cell(r, 9).value or "")
        data[coin_s] = {
            "Moneda": coin_s,
            "Par": par_s,
            "Dias_Perdedora": dias,
            "Alertas_Negativas": alertas,
            "Peor_Caida_Pct": peor,
            "Cambio_Prom_Pct": prom,
            "Precio_Min_Hist": pmin,
            "Ultimo_Precio_Hist": pult,
            "Ultima_Fecha": fult,
            "dias_contados_hoy": False,
        }
    return data


def leer_flags_cruce(ws: openpyxl.worksheet.worksheet.Worksheet) -> Dict[str, Tuple[bool, bool]]:
    flags: Dict[str, Tuple[bool, bool]] = {}
    for r in range(5, ws.max_row + 1):
        coin = ws.cell(r, 1).value
        if not coin:
            continue
        coin_s = str(coin).strip().upper()
        en_gan = bool(ws.cell(r, 8).value)
        en_pe = bool(ws.cell(r, 9).value)
        flags[coin_s] = (en_gan, en_pe)
    return flags


def leer_bitacora_previa(wb: openpyxl.Workbook, fecha_hoy: str) -> List[dict]:
    """Recupera filas de bitácora de días anteriores en 6_REPORTE_DIARIO_FAV."""
    name = "6_REPORTE_DIARIO_FAV"
    if name not in wb.sheetnames:
        return []
    ws = wb[name]
    prev_rows: List[dict] = []
    marker_row = None
    for r in range(1, ws.max_row + 1):
        val = str(ws.cell(r, 1).value or "")
        if "BITÁCORA DIARIA" in val:
            marker_row = r
            break
    if marker_row is None:
        return []
    for r in range(marker_row + 2, ws.max_row + 1):
        fecha = str(ws.cell(r, 1).value or "").strip()
        if not fecha or fecha == fecha_hoy:
            continue
        prev_rows.append({
            "fecha": fecha,
            "top_coin": ws.cell(r, 2).value or "-",
            "pct_ratio": ws.cell(r, 3).value if ws.cell(r, 3).value is not None else 0.0,
            "n_caida": ws.cell(r, 4).value if ws.cell(r, 4).value is not None else 0,
            "n_rebote": ws.cell(r, 5).value if ws.cell(r, 5).value is not None else 0,
            "en_top": ws.cell(r, 6).value or "Ninguna",
            "nota": ws.cell(r, 7).value or "",
        })
    return prev_rows


def construir_resumen_limpio(
    wb: openpyxl.Workbook,
    top10: List[Tuple[str, str, float, float, float]],
    seg_rows: List[Tuple[str, float, float, float]],
    hist_map: Dict[str, dict],
    art_now: str,
) -> None:
    name = "0_RESUMEN_LIMPIO"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name, 0)
    ws.views.sheetView[0].showGridLines = True

    navy_fill = PatternFill("solid", fgColor="1E242B")
    sub_fill = PatternFill("solid", fgColor="F3F4F6")
    hdr_fill = PatternFill("solid", fgColor="2C3540")
    zebra_fill = PatternFill("solid", fgColor="F9FAFB")
    drop_fill = PatternFill("solid", fgColor="FDECEC")
    pos_fill = PatternFill("solid", fgColor="EAF7EE")

    thin_side = Side(style="thin", color="D1D5DB")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, italic=True, color="374151")
    font_sec = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10, color="111827")
    font_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    font_drop = Font(name="Calibri", size=10, bold=True, color="991B1B")
    font_pos = Font(name="Calibri", size=10, bold=True, color="166534")

    ws.merge_cells("A1:K1")
    ws["A1"] = "PERDEDORAS BINANCE — VISTA LIMPIA (ESTILO GANADORAS)"
    ws["A1"].font = font_title
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:K2")
    ws["A2"] = f"Corte: {art_now} | Solo lo esencial: N°, Moneda, Precio, Caída 24h y Días Hist."
    ws["A2"].font = font_sub
    ws["A2"].fill = sub_fill
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # Bloque izquierdo: Top 10
    ws.merge_cells("A4:E4")
    ws["A4"] = "TOP 10 PERDEDORAS DEL DÍA (SPOT)"
    ws["A4"].font = font_sec
    ws["A4"].fill = navy_fill
    ws["A4"].alignment = Alignment(horizontal="center", vertical="center")

    for c_idx, h in enumerate(["N°", "Moneda", "Precio ($)", "Caída 24h", "Días Hist."], 1):
        cell = ws.cell(5, c_idx, h)
        cell.font = font_hdr
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for i, (coin, _par, precio, pct, _vol) in enumerate(top10[:10]):
        r = 6 + i
        dias = int(hist_map.get(coin, {}).get("Dias_Perdedora", 1))
        vals = [i + 1, coin, precio, pct / 100.0, dias]
        for c_idx, v in enumerate(vals, 1):
            cell = ws.cell(r, c_idx, v)
            cell.border = border
            if i % 2 == 1:
                cell.fill = zebra_fill
            if c_idx == 1:
                cell.font = font_data
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 2:
                cell.font = font_bold
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            elif c_idx == 3:
                cell.font = font_data
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = fmt_excel_precio(precio)
            elif c_idx == 4:
                cell.font = font_drop
                cell.fill = drop_fill
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.0%"
            elif c_idx == 5:
                cell.font = font_data
                cell.alignment = Alignment(horizontal="center", vertical="center")

    # Bloque derecho: Seguidoras
    ws.merge_cells("G4:K4")
    ws["G4"] = "MIS SEGUIDORAS (ORDENADAS POR CAÍDA)"
    ws["G4"].font = font_sec
    ws["G4"].fill = navy_fill
    ws["G4"].alignment = Alignment(horizontal="center", vertical="center")

    for offset, h in enumerate(["N°", "Moneda", "Precio ($)", "Caída 24h", "Estado"]):
        c_idx = 7 + offset
        cell = ws.cell(5, c_idx, h)
        cell.font = font_hdr
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for i, (coin, precio, pct, _vol) in enumerate(seg_rows):
        r = 6 + i
        estado = "EN CAÍDA" if pct < -0.5 else ("PLANA" if pct <= 0.5 else "REBOTE")
        vals = [i + 1, coin, precio, pct / 100.0, estado]
        for offset, v in enumerate(vals):
            c_idx = 7 + offset
            cell = ws.cell(r, c_idx, v)
            cell.border = border
            if i % 2 == 1:
                cell.fill = zebra_fill
            if offset == 0:
                cell.font = font_data
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif offset == 1:
                cell.font = font_bold
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            elif offset == 2:
                cell.font = font_data
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = fmt_excel_precio(precio)
            elif offset == 3:
                if pct < 0:
                    cell.font = font_drop
                    cell.fill = drop_fill
                else:
                    cell.font = font_pos
                    cell.fill = pos_fill
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.0%"
            elif offset == 4:
                cell.font = font_drop if pct < -0.5 else (font_pos if pct > 0.5 else font_data)
                cell.alignment = Alignment(horizontal="center", vertical="center")

    widths = {
        "A": 7, "B": 13, "C": 15, "D": 12, "E": 11,
        "F": 4,
        "G": 7, "H": 13, "I": 15, "J": 12, "K": 13,
    }
    for col_l, w in widths.items():
        ws.column_dimensions[col_l].width = w
    max_r = max(16, 6 + max(len(top10), len(seg_rows)))
    ws.row_dimensions[4].height = 22
    ws.row_dimensions[5].height = 22
    for r in range(6, max_r + 1):
        ws.row_dimensions[r].height = 20
    ws.freeze_panes = "A6"


def construir_reporte_diario_fav(
    wb: openpyxl.Workbook,
    top10: List[Tuple[str, str, float, float, float]],
    seg_rows: List[Tuple[str, float, float, float]],
    hist_map: Dict[str, dict],
    fecha_hoy: str,
    art_now: str,
    prev_log: List[dict],
) -> None:
    name = "6_REPORTE_DIARIO_FAV"
    if name in wb.sheetnames:
        del wb[name]
    ws = wb.create_sheet(name)
    ws.views.sheetView[0].showGridLines = True

    navy_fill = PatternFill("solid", fgColor="1E242B")
    sub_fill = PatternFill("solid", fgColor="F3F4F6")
    hdr_fill = PatternFill("solid", fgColor="2C3540")
    zebra_fill = PatternFill("solid", fgColor="F9FAFB")
    drop_fill = PatternFill("solid", fgColor="FDECEC")
    pos_fill = PatternFill("solid", fgColor="EAF7EE")
    flat_fill = PatternFill("solid", fgColor="F3F4F6")

    thin_side = Side(style="thin", color="D1D5DB")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=10, italic=True, color="374151")
    font_sec = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10, color="111827")
    font_bold = Font(name="Calibri", size=10, bold=True, color="111827")
    font_drop = Font(name="Calibri", size=10, bold=True, color="991B1B")
    font_pos = Font(name="Calibri", size=10, bold=True, color="166534")

    ws.merge_cells("A1:I1")
    ws["A1"] = "6. REPORTE DIARIO — FAVORITAS / SEGUIDORAS Y CAÍDAS"
    ws["A1"].font = font_title
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:I2")
    ws["A2"] = f"Actualizado: {art_now} | Ordenadas de mayor a menor caída del día (formato limpio)"
    ws["A2"].font = font_sub
    ws["A2"].fill = sub_fill
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    ws.merge_cells("A4:I4")
    ws["A4"] = f"DÍA {fecha_hoy} — FAVORITAS / SEGUIDORAS (ORDENADAS POR CAÍDA)"
    ws["A4"].font = font_sec
    ws["A4"].fill = navy_fill
    ws["A4"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[4].height = 22

    headers = [
        "N°", "Fecha", "Moneda", "Precio ($)", "Caída 24h",
        "Peor Caída Hist.", "Días Hist.", "En Top 10", "Estado",
    ]
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(5, c_idx, h)
        cell.font = font_hdr
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[5].height = 22

    top_coins = {x[0] for x in top10}
    for i, (coin, precio, pct, _vol) in enumerate(seg_rows):
        r = 6 + i
        h_info = hist_map.get(coin, {})
        peor_val = float(h_info.get("Peor_Caida_Pct", pct if pct < 0 else 0.0))
        dias_val = int(h_info.get("Dias_Perdedora", 0))
        en_top = "SÍ" if coin in top_coins else "No"
        estado = "EN CAÍDA" if pct < -0.5 else ("PLANA" if pct <= 0.5 else "REBOTE")

        vals = [i + 1, fecha_hoy, coin, precio, pct / 100.0, peor_val / 100.0, dias_val, en_top, estado]
        for c_idx, v in enumerate(vals, 1):
            cell = ws.cell(r, c_idx, v)
            cell.border = border
            if i % 2 == 1:
                cell.fill = zebra_fill
            if c_idx in (1, 2, 7, 8):
                cell.font = font_data
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 3:
                cell.font = font_bold
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            elif c_idx == 4:
                cell.font = font_data
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = fmt_excel_precio(precio)
            elif c_idx == 5:
                cell.font = font_drop if pct < 0 else font_pos
                cell.fill = drop_fill if pct < 0 else pos_fill
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.0%"
            elif c_idx == 6:
                cell.font = font_drop if peor_val < 0 else font_data
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.0%"
            elif c_idx == 9:
                cell.font = font_drop if estado == "EN CAÍDA" else (font_pos if estado == "REBOTE" else font_data)
                cell.fill = drop_fill if estado == "EN CAÍDA" else (pos_fill if estado == "REBOTE" else flat_fill)
                cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[r].height = 20

    start_log = 6 + len(seg_rows) + 2
    ws.merge_cells(start_row=start_log, start_column=1, end_row=start_log, end_column=9)
    hdr_log = ws.cell(start_log, 1, "BITÁCORA DIARIA (REGISTRO POR DÍA — SE ACUMULA EN CADA CORRIDA)")
    hdr_log.font = font_sec
    hdr_log.fill = navy_fill
    hdr_log.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[start_log].height = 22

    log_headers = ["Fecha", "Top Caída Favorita", "% Caída", "Monedas en Caída", "Monedas en Rebote", "En Top 10", "Notas"]
    ws.merge_cells(start_row=start_log + 1, start_column=7, end_row=start_log + 1, end_column=9)
    for c_idx in range(1, 10):
        cell = ws.cell(start_log + 1, c_idx, log_headers[c_idx - 1] if c_idx <= 7 else None)
        cell.font = font_hdr
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[start_log + 1].height = 20

    peor_fav = seg_rows[0] if seg_rows else ("-", 0.0, 0.0, 0.0)
    n_caida = sum(1 for _c, _p, pct, _v in seg_rows if pct < -0.5)
    n_rebote = sum(1 for _c, _p, pct, _v in seg_rows if pct > 0.5)
    en_top_lista = ", ".join([c for c, _p, _pct, _v in seg_rows if c in top_coins]) or "Ninguna"

    all_log = list(prev_log) + [{
        "fecha": fecha_hoy,
        "top_coin": peor_fav[0],
        "pct_ratio": peor_fav[2] / 100.0,
        "n_caida": n_caida,
        "n_rebote": n_rebote,
        "en_top": en_top_lista,
        "nota": f"Corte {art_now}",
    }]

    for idx_l, entry in enumerate(all_log):
        r_l = start_log + 2 + idx_l
        ws.merge_cells(start_row=r_l, start_column=7, end_row=r_l, end_column=9)
        vals_l = [
            entry["fecha"], entry["top_coin"], entry["pct_ratio"],
            entry["n_caida"], entry["n_rebote"], entry["en_top"], entry["nota"],
            None, None,
        ]
        for c_idx in range(1, 10):
            cell = ws.cell(r_l, c_idx, vals_l[c_idx - 1])
            cell.border = border
            cell.font = font_data
            if c_idx == 3:
                cell.font = font_drop if (entry["pct_ratio"] or 0) < 0 else font_pos
                cell.fill = drop_fill if (entry["pct_ratio"] or 0) < 0 else pos_fill
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (1, 2, 4, 5):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[r_l].height = 20

    widths = {
        "A": 8, "B": 13, "C": 13, "D": 15, "E": 13,
        "F": 15, "G": 12, "H": 12, "I": 13,
    }
    for col_l, w in widths.items():
        ws.column_dimensions[col_l].width = w
    ws.freeze_panes = "A6"


def actualizar_libro_maestro(
    top10: List[Tuple[str, str, float, float, float]],
    seg_rows: List[Tuple[str, float, float, float]],
    art_now: str,
) -> Path:
    target_path = resolver_ruta_excel(EXCEL_FILE)
    wb = openpyxl.load_workbook(target_path) if target_path.is_file() else openpyxl.Workbook()

    asegurar_estructura_libro(wb)

    now_utc = datetime.now(timezone.utc)
    fecha_hoy = now_utc.strftime("%Y-%m-%d")
    hora_hoy = now_utc.strftime("%H:%M:%S")
    prev_log = leer_bitacora_previa(wb, fecha_hoy)

    ws_hist = wb["2_HISTORIAL_PERDEDORAS"]
    ws_cruce = wb["4_CRUCE_GANADORAS_PE"]
    ws_top10 = wb["1_TOP10_PERDEDORAS"]
    ws_fav = wb["3_FAVORITAS_PERDEDORAS"]
    ws_kpi = wb["0_DASHBOARD_KPI"]
    ws_chart = wb["CHART_DATA"]

    hist_map = leer_historial_existente(ws_hist)
    flags_map = leer_flags_cruce(ws_cruce)

    for coin, par, precio, pct, _vol in top10:
        entry = hist_map.get(coin)
        if entry is None:
            hist_map[coin] = {
                "Moneda": coin,
                "Par": par,
                "Dias_Perdedora": 1,
                "Alertas_Negativas": 1,
                "Peor_Caida_Pct": pct,
                "Cambio_Prom_Pct": pct,
                "Precio_Min_Hist": precio,
                "Ultimo_Precio_Hist": precio,
                "Ultima_Fecha": fecha_hoy,
                "dias_contados_hoy": True,
            }
        else:
            prev_n = max(entry["Alertas_Negativas"], 0)
            new_n = prev_n + 1
            new_prom = ((entry["Cambio_Prom_Pct"] * prev_n) + pct) / new_n
            if entry["Ultima_Fecha"] != fecha_hoy and not entry["dias_contados_hoy"]:
                entry["Dias_Perdedora"] += 1
                entry["dias_contados_hoy"] = True
            elif entry["Dias_Perdedora"] == 0:
                entry["Dias_Perdedora"] = 1
            entry["Alertas_Negativas"] = new_n
            entry["Peor_Caida_Pct"] = min(entry["Peor_Caida_Pct"], pct) if entry["Peor_Caida_Pct"] < 0 else pct
            entry["Cambio_Prom_Pct"] = new_prom
            entry["Precio_Min_Hist"] = min(entry["Precio_Min_Hist"], precio) if entry["Precio_Min_Hist"] > 0 else precio
            entry["Ultimo_Precio_Hist"] = precio
            entry["Ultima_Fecha"] = fecha_hoy

    hist_sorted = sorted(
        hist_map.values(),
        key=lambda x: (-x["Dias_Perdedora"], x["Peor_Caida_Pct"]),
    )

    zebra = PatternFill("solid", fgColor="F7F9FC")
    red_fill = PatternFill("solid", fgColor="FCE8E6")
    border = Border(
        left=Side(style="thin", color="D0D7DE"),
        right=Side(style="thin", color="D0D7DE"),
        top=Side(style="thin", color="D0D7DE"),
        bottom=Side(style="thin", color="D0D7DE"),
    )

    # 1. Actualizar 1_TOP10_PERDEDORAS
    ws_top10["A2"] = f"Corte: {fecha_hoy} {hora_hoy} UTC | Excluye estables y pares sintéticos sufijo B"
    limpiar_filas_desde(ws_top10, 5)
    for i, (coin, par, precio, pct, _vol) in enumerate(top10):
        rr = 5 + i
        h = hist_map.get(coin, {})
        vals = [
            coin, par, fecha_hoy, hora_hoy, precio, pct,
            int(h.get("Dias_Perdedora", 1)),
            int(h.get("Alertas_Negativas", 1)),
            float(h.get("Peor_Caida_Pct", pct)),
        ]
        for j, v in enumerate(vals, 1):
            c = ws_top10.cell(rr, j, v)
            c.font = Font(name="Calibri", size=9.5, color="111827")
            if i % 2 == 1:
                c.fill = zebra
            c.border = border
            if j == 5:
                c.number_format = "$#,##0.000000"
            elif j in (6, 9):
                c.number_format = "0.00"

    # 2. Actualizar 2_HISTORIAL_PERDEDORAS
    limpiar_filas_desde(ws_hist, 5)
    for i, h in enumerate(hist_sorted):
        rr = 5 + i
        vals = [
            h["Moneda"], h["Par"], h["Dias_Perdedora"], h["Alertas_Negativas"],
            round(h["Peor_Caida_Pct"], 2), round(h["Cambio_Prom_Pct"], 2),
            h["Precio_Min_Hist"], h["Ultimo_Precio_Hist"], h["Ultima_Fecha"],
        ]
        for j, v in enumerate(vals, 1):
            c = ws_hist.cell(rr, j, v)
            c.font = Font(name="Calibri", size=9.5, color="111827")
            if i % 2 == 1:
                c.fill = zebra
            c.border = border
            if j in (5, 6):
                c.number_format = "0.00"
            elif j in (7, 8):
                c.number_format = "$#,##0.000000"
    if hist_sorted:
        reemplazar_formato_condicional_menor_que(
            ws_hist, f"E5:E{4 + len(hist_sorted)}", "-30", red_fill
        )

    # 3. Actualizar 3_FAVORITAS_PERDEDORAS
    limpiar_filas_desde(ws_fav, 5)
    for i, (coin, precio, pct, _vol) in enumerate(seg_rows):
        rr = 5 + i
        h = hist_map.get(coin)
        dias_h = int(h["Dias_Perdedora"]) if h else 0
        peor_h = round(float(h["Peor_Caida_Pct"]), 2) if h else 0.0
        ult_f = h["Ultima_Fecha"] if h else "Sin registro"
        vals = [coin, f"{coin}USDT", precio, round(pct, 2), dias_h, peor_h, ult_f]
        for j, v in enumerate(vals, 1):
            c = ws_fav.cell(rr, j, v)
            c.font = Font(name="Calibri", size=9.5, color="111827")
            if i % 2 == 1:
                c.fill = zebra
            c.border = border
            if j == 3:
                c.number_format = "$#,##0.000000"
            elif j in (4, 6):
                c.number_format = "0.00"

    # 4. Actualizar 4_CRUCE_GANADORAS_PE
    seg_set = set(SEGUIDORAS)
    limpiar_filas_desde(ws_cruce, 5)
    for i, h in enumerate(hist_sorted):
        rr = 5 + i
        coin = h["Moneda"]
        es_seg = coin in seg_set
        en_gan, en_pe = flags_map.get(coin, (False, False))
        if en_gan and en_pe:
            estado = "GIRO_Y_RADAR_PE"
        elif en_gan:
            estado = "GIRO_A_GANADORA"
        elif en_pe:
            estado = "RADAR_PRE_EXPLOSION"
        elif es_seg:
            estado = "SEGUIDORA_EN_CAIDA"
        else:
            estado = "SOLO_CAIDA"
        vals = [
            coin, h["Par"], h["Dias_Perdedora"], h["Alertas_Negativas"],
            round(h["Peor_Caida_Pct"], 2), h["Ultima_Fecha"],
            es_seg, en_gan, en_pe, estado,
        ]
        for j, v in enumerate(vals, 1):
            c = ws_cruce.cell(rr, j, v)
            c.font = Font(name="Calibri", size=9.5, color="111827")
            if i % 2 == 1:
                c.fill = zebra
            c.border = border
            if j == 5:
                c.number_format = "0.00"

    # 5. Actualizar CHART_DATA y 0_DASHBOARD_KPI
    limpiar_filas_desde(ws_chart, 2)
    for i, (coin, _par, _precio, pct, _vol) in enumerate(top10):
        ws_chart.cell(2 + i, 1, coin)
        ws_chart.cell(2 + i, 2, round(pct, 2))

    max_hist_row = max(5, 4 + len(hist_sorted))
    kpi_rows = [
        ["Fecha Corte Historial Negativo", fecha_hoy, "Actualizado en vivo (< 0%)"],
        ["Monedas Únicas con Caída", f"=COUNTA('2_HISTORIAL_PERDEDORAS'!A5:A{max_hist_row})", "Referencia en hoja 2"],
        ["Total Alertas Negativas", f"=SUM('2_HISTORIAL_PERDEDORAS'!D5:D{max_hist_row})", "Registros limpios sin rebotes positivos"],
        ["Monedas Seguidoras (Watchlist)", len(seg_rows), "Ordenadas por mayor caída"],
        ["Cruces en Ganadoras (Ref.)", f"=COUNTIF('4_CRUCE_GANADORAS_PE'!H5:H{max_hist_row},TRUE)", "Coincidencia con libros de referencia"],
        ["Cruces en Pre-Explosión (Ref.)", f"=COUNTIF('4_CRUCE_GANADORAS_PE'!I5:I{max_hist_row},TRUE)", "Coincidencia con radar/matriz"],
    ]
    limpiar_filas_desde(ws_kpi, 5)
    for i, row in enumerate(kpi_rows):
        rr = 5 + i
        for j, v in enumerate(row, 1):
            c = ws_kpi.cell(rr, j, v)
            c.font = Font(name="Calibri", size=9.5, color="111827")
            if i % 2 == 1:
                c.fill = zebra
            c.border = border

    ws_kpi._charts.clear()
    if top10:
        chart = BarChart()
        chart.type = "bar"
        chart.style = 10
        chart.title = "Top 10 Últimas Perdedoras (Cambio %)"
        data_ref = Reference(ws_chart, min_col=2, min_row=1, max_row=1 + len(top10))
        cats_ref = Reference(ws_chart, min_col=1, min_row=2, max_row=1 + len(top10))
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.width = 18
        chart.height = 10
        ws_kpi.add_chart(chart, "A12")

    # 6. Construir viñeta 6 (bitácora diaria acumulable) y 0_RESUMEN_LIMPIO al inicio
    construir_reporte_diario_fav(wb, top10, seg_rows, hist_map, fecha_hoy, art_now, prev_log)
    construir_resumen_limpio(wb, top10, seg_rows, hist_map, art_now)

    for ws in (ws_top10, ws_hist, ws_fav, ws_cruce, ws_kpi):
        for j in range(1, ws.max_column + 1):
            col_l = get_column_letter(j)
            cur_w = ws.column_dimensions[col_l].width or 14
            ws.column_dimensions[col_l].width = max(12, min(42, cur_w))

    wb.save(target_path)
    return target_path


def main() -> None:
    tickers = fetch_tickers_24h()
    if not tickers:
        print("[ERROR] No se pudieron obtener tickers de Binance.")
        return

    now_art = datetime.now(ART_TZ).strftime("%Y-%m-%d %H:%M ART")
    fecha_hoy = datetime.now(ART_TZ).strftime("%Y-%m-%d")

    candidatos: List[Tuple[str, str, float, float, float]] = []
    por_moneda: Dict[str, Tuple[float, float, float]] = {}

    for t in tickers:
        sym = str(t.get("symbol", "")).upper()
        if not sym.endswith("USDT"):
            continue
        base = sym[:-4]
        try:
            precio = float(t.get("lastPrice", 0.0))
            pct = float(t.get("priceChangePercent", 0.0))
            vol = float(t.get("quoteVolume", 0.0))
        except (TypeError, ValueError):
            continue
        if precio <= 0:
            continue

        por_moneda[base] = (precio, pct, vol)

        if es_par_spot_limpio(sym) and pct < 0 and vol >= MIN_VOL_MKT_LOSERS:
            candidatos.append((base, sym, precio, pct, vol))

    candidatos.sort(key=lambda x: x[3])
    top10 = candidatos[:TOP_MKT_LOSERS]

    seg_rows: List[Tuple[str, float, float, float]] = []
    for coin in SEGUIDORAS:
        if coin in por_moneda:
            p, pct, vol = por_moneda[coin]
            seg_rows.append((coin, p, pct, vol))
    seg_rows.sort(key=lambda x: x[2])

    saved = actualizar_libro_maestro(top10, seg_rows, now_art)
    print(f"[OK] Excel actualizado: {saved} ({time.strftime('%Y-%m-%d %H:%M:%S UTC', time.gmtime())})")

    lineas_top10 = [
        f"📉 TOP {len(top10)} PERDEDORAS DEL DÍA (SPOT)",
        f"🗓 {now_art}",
        "",
    ]
    for i, (coin, _par, precio, pct, vol) in enumerate(top10, 1):
        vol_m = vol / 1_000_000
        lineas_top10.append(
            f"{i}. {coin} | {fmt_precio(precio)} | {pct:+.2f}% | Vol ${vol_m:.1f}M"
        )
    enviar_telegram("\n".join(lineas_top10))

    time.sleep(0.5)

    lineas_seg = [
        "🎯 MIS SEGUIDORAS (ORDENADAS POR CAÍDA)",
        f"🗓 {now_art}",
        "",
    ]
    if seg_rows:
        for i, (coin, precio, pct, _vol) in enumerate(seg_rows, 1):
            marca = "🔴" if pct < 0 else "🟢"
            lineas_seg.append(f"{i}. {marca} {coin} | {fmt_precio(precio)} | {pct:+.2f}%")
    else:
        lineas_seg.append("Sin datos disponibles para la lista configurada.")
    enviar_telegram("\n".join(lineas_seg))

    if SEND_EXCEL_TELEGRAM:
        time.sleep(0.5)
        enviar_documento_telegram(
            saved,
            caption=f"📘 {saved.name} • {fecha_hoy} ({now_art})",
        )


if __name__ == "__main__":
    main()
