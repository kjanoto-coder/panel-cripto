#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CONSTRUCTOR EXCEL MAESTRO UNIFICADO • CARRIL RÁPIDO 3X3 + CARRIL LENTO SWING
============================================================================
Combina los estados vivos de ambos motores independientes en un único archivo
`REGISTRO_TRADER_IA_MAESTRO.xlsx` con 5 hojas sincronizadas.
"""

import os
import json
import uuid
import math
from datetime import datetime, timezone, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TZ_ART = timezone(timedelta(hours=-3))


def _f(val, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    if isinstance(val, (int, float)):
        v = float(val)
        return v if math.isfinite(v) else float(default)
    try:
        v = float(str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip())
        return v if math.isfinite(v) else float(default)
    except Exception:
        return float(default)


def _leer_json_seguro(ruta: str) -> dict:
    if not ruta or not os.path.isfile(ruta):
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as fp:
            d = json.load(fp)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def generar_excel_maestro_unificado(
    ruta_estado_rapido: str = "estado_trader_ia_autonomo.json",
    ruta_estado_lento: str = "estado_trader_lento.json",
    ruta_excel_salida: str = "REGISTRO_TRADER_IA_MAESTRO.xlsx",
    estado_rapido_override: dict = None,
    estado_lento_override: dict = None,
) -> str:
    est_rapido = estado_rapido_override if isinstance(estado_rapido_override, dict) else _leer_json_seguro(ruta_estado_rapido)
    est_lento = estado_lento_override if isinstance(estado_lento_override, dict) else _leer_json_seguro(ruta_estado_lento)

    ts_art = datetime.now(TZ_ART).strftime("%Y-%m-%d %H:%M:%S ART")
    wb = Workbook()
    wb.remove(wb.active)

    font_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")
    fill_banner = PatternFill(fill_type="solid", start_color="FF0F172A", end_color="FF0F172A")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    fill_header = PatternFill(fill_type="solid", start_color="FF1E293B", end_color="FF1E293B")
    font_data = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
    font_bold = Font(name="Calibri", size=10, bold=True, color="FF0F172A")

    fill_azul = PatternFill(fill_type="solid", start_color="FFDBEAFE", end_color="FFDBEAFE")
    fill_amarillo = PatternFill(fill_type="solid", start_color="FFFEF3C7", end_color="FFFEF3C7")
    fill_verde = PatternFill(fill_type="solid", start_color="FFDCFCE7", end_color="FFDCFCE7")
    fill_rojo = PatternFill(fill_type="solid", start_color="FFFEE2E2", end_color="FFFEE2E2")
    thin_side = Side(style="thin", color="FFCBD5E1")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def _crear_hoja(nombre: str, banner: str, headers: list, filas: list, fill=None, bold_col1: bool = False):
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

        datos = filas or [["Sin registros todavía"] + [""] * (len(headers) - 1)]
        for r_idx, fila in enumerate(datos, 4):
            for c_idx in range(1, len(headers) + 1):
                val = fila[c_idx - 1] if c_idx - 1 < len(fila) else ""
                cc = ws.cell(r_idx, c_idx, val)
                cc.font = font_bold if (bold_col1 and c_idx == 1) else font_data
                if fill:
                    cc.fill = fill
                cc.border = border_cell

        for i in range(1, len(headers) + 1):
            col_letter = ws.cell(3, i).column_letter
            max_len = max([len(str(headers[i - 1]))] + [len(str(r[i - 1])) for r in datos if i - 1 < len(r)])
            ws.column_dimensions[col_letter].width = min(48, max(16, max_len + 3))

    # --- DATOS CARRIL RÁPIDO ---
    v2_rap = (est_rapido.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    calc_rap = ((est_rapido.get("vineta_4_aprendizaje_y_calculadora") or {}).get("calculadora_meta") or {})
    cap_rap = _f(calc_rap.get("capital_rapido_usd"), 1800.0)
    cob_rap = _f(calc_rap.get("pnl_cerrado_sprint_usd"), 0.0)
    viv_rap = round(sum(_f(t.get("pnl_vivo_usd"), 0.0) for t in v2_rap), 2)
    tot_rap = round(cob_rap + viv_rap, 2)
    act_rap = str(est_rapido.get("actualizado_art") or "Sin sincronizar")

    # --- DATOS CARRIL LENTO ---
    cupos_len = est_lento.get("cupos_acumulacion") or []
    stats_len = est_lento.get("estadisticas") or {}
    cap_len = _f(est_lento.get("capital_lento_usd"), 1700.0)
    cob_len = _f(stats_len.get("pnl_cerrado_usd"), 0.0)
    viv_len = round(sum(_f(c.get("pnl_vivo_usd"), 0.0) for c in cupos_len), 2)
    tot_len = round(cob_len + viv_len, 2)
    act_len = str(est_lento.get("actualizado_art") or "Sin sincronizar")

    # --- 1. HOJA RESUMEN GLOBAL ---
    cap_total = round(cap_rap + cap_len, 2)
    cob_total = round(cob_rap + cob_len, 2)
    viv_total = round(viv_rap + viv_len, 2)
    neto_global = round(tot_rap + tot_len, 2)

    filas_resumen = [
        ["CARRIL RÁPIDO (Relevo Caliente 3x3 • Rojas)", cap_rap, cob_rap, viv_rap, tot_rap, act_rap, "Corte -0.50% | Tol.0 +0.45% | Trailing sin techo"],
        ["CARRIL LENTO (Acumulación Swing • Hasta que suba)", cap_len, cob_len, viv_len, tot_len, act_len, "Piso Bóveda | Toma 50% al +25% | Trailing 4H -4.5%"],
        ["TOTAL CONSOLIDADO CUENTA SPOT", cap_total, cob_total, viv_total, neto_global, ts_art, "Fees Spot 0.20% ida/vuelta ya descontados"],
    ]
    _crear_hoja(
        "1_RESUMEN_GLOBAL",
        f"REPORTE MAESTRO UNIFICADO • TRADER IA AUTÓNOMO • {ts_art}",
        ["Módulo / Carril", "Capital Asignado ($)", "Ganancia Cobrada ($)", "Flotante Vivo ($)", "Resultado Neto ($)", "Última Actualización", "Regla Operativa"],
        filas_resumen,
        fill=fill_azul,
        bold_col1=True,
    )

    # --- 2. HOJA CARRIL RÁPIDO 3X3 ---
    _crear_hoja(
        "2_CARRIL_RAPIDO_3X3",
        f"CARRIL RÁPIDO PRE-EXPLOSIÓN • FRANCOTIRADORES ROJOS 3X3 • {act_rap}",
        ["Trader", "Estado", "Moneda", "Entrada ($)", "Pico ($)", "Max %", "Actual ($)", "Stop Activo ($)", "Rend Neto %", "PnL Neto ($)", "3 Relevos en Recámara"],
        [
            [
                t.get("trader"), t.get("estado"), t.get("ticker"), t.get("precio_entrada"),
                t.get("pico_subida"), t.get("max_subida_pct"), t.get("precio_actual"),
                t.get("stop_loss"), t.get("rend_actual_pct"), t.get("pnl_vivo_usd"), t.get("siguiente_relevo"),
            ]
            for t in v2_rap
        ],
        fill=fill_amarillo,
        bold_col1=True,
    )

    # --- 3. HOJA CARRIL LENTO SWING ---
    _crear_hoja(
        "3_CARRIL_LENTO_SWING",
        f"CARRIL LENTO • CARTERA DE MADURACIÓN HASTA QUE SUBA • {act_len}",
        ["Cupo", "Estado", "Moneda", "Días Hold", "Fracción", "Entrada ($)", "Pico ($)", "Actual ($)", "Rend Neto %", "PnL Vivo ($)", "Stop Estructural ($)"],
        [
            [
                c.get("trader"), c.get("estado"), c.get("ticker"), c.get("dias_en_cartera"),
                c.get("fraccion_viva"), c.get("precio_entrada"), c.get("pico_subida"),
                c.get("precio_actual"), c.get("rend_neto_pct"), c.get("pnl_vivo_usd"), c.get("stop_estructural"),
            ]
            for c in cupos_len
        ],
        fill=fill_verde,
        bold_col1=True,
    )

    # --- 4. HOJA HISTORIAL DE CIERRES UNIFICADO ---
    cierres_rap = ((est_rapido.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or [])
    cierres_len = est_lento.get("historial_cierres") or []
    cierres_todos = []

    for h in cierres_rap:
        cierres_todos.append({
            "hora": str(h.get("hora_cierre") or ""),
            "carril": "RÁPIDO (ROJAS)",
            "trader": h.get("trader"),
            "ticker": h.get("ticker"),
            "tipo": h.get("tipo_salida"),
            "entrada": h.get("precio_entrada"),
            "pico": h.get("pico_subida"),
            "salida": h.get("precio_salida"),
            "rend": h.get("rend_pct"),
            "pnl": h.get("pnl_usd"),
            "detalle": h.get("detalle") or "",
        })
    for h in cierres_len:
        cierres_todos.append({
            "hora": str(h.get("hora_cierre") or ""),
            "carril": "LENTO (SWING)",
            "trader": h.get("trader"),
            "ticker": h.get("ticker"),
            "tipo": h.get("tipo_salida"),
            "entrada": h.get("precio_entrada"),
            "pico": h.get("pico_subida"),
            "salida": h.get("precio_salida"),
            "rend": h.get("rend_pct"),
            "pnl": h.get("pnl_usd"),
            "detalle": f"Hold {h.get('dias_hold', 0)}d",
        })

    cierres_todos.sort(key=lambda x: x["hora"], reverse=True)
    _crear_hoja(
        "4_HISTORIAL_CIERRES_TOTAL",
        f"HISTORIAL UNIFICADO DE OPERACIONES CERRADAS (FEES 0.20% DESCONTADOS) • {ts_art}",
        ["Fecha / Hora", "Carril", "Trader", "Moneda", "Motivo Salida", "Entrada ($)", "Pico ($)", "Salida ($)", "Rend Neto %", "PnL Neto ($)", "Detalle"],
        [
            [
                x["hora"], x["carril"], x["trader"], x["ticker"], x["tipo"],
                x["entrada"], x["pico"], x["salida"], x["rend"], x["pnl"], x["detalle"],
            ]
            for x in cierres_todos[:250]
        ],
        fill=fill_azul,
    )

    # --- 5. HOJA COLCHÓN ROJO JEFE ---
    mesa_roja = (est_rapido.get("vineta_3_mesa_limpia_jefe") or {}).get("rojas") or []
    _crear_hoja(
        "5_COLCHON_ROJO_JEFE",
        f"COLCHÓN DE MONEDAS ROJAS APROBADAS POR JEFE • {act_rap}",
        ["Rank", "Moneda", "Estado 5m", "Calor 5m", "Alin 5m", "Vol 5m", "Taker %", "RSI 5m", "Precio ($)", "Score Jefe"],
        [
            [
                x.get("rank_jefe"), x.get("ticker"), x.get("estado_grafico"), x.get("calor_relevo"),
                x.get("alineacion_5m"), x.get("vol_surge_5m"), x.get("taker_buy_pct"),
                x.get("rsi_5m"), x.get("precio_actual"), x.get("score"),
            ]
            for x in mesa_roja
        ],
        fill=fill_rojo,
    )

    tmp_xlsx = f"{ruta_excel_salida}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp.xlsx"
    try:
        wb.save(tmp_xlsx)
        os.replace(tmp_xlsx, ruta_excel_salida)
    finally:
        if os.path.exists(tmp_xlsx):
            try:
                os.remove(tmp_xlsx)
            except Exception:
                pass
    return ruta_excel_salida
