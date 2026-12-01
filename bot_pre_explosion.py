import os
import sys
import glob
import logging
import subprocess
from datetime import datetime, timezone, timedelta

for mod, pkg in [
    ("pandas", "pandas"),
    ("numpy", "numpy"),
    ("openpyxl", "openpyxl"),
]:
    try:
        __import__(mod)
    except ImportError:
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])
        except Exception:
            pass

import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("unificar_excel_pre_explosion")

TZ_ART = timezone(timedelta(hours=-3))

ARCHIVO_BASE_10 = "AUDITORIA_PRE_EXPLOSION (10).xlsx"
ARCHIVO_SALIDA = "AUDITORIA_PRE_EXPLOSION_UNIFICADO.xlsx"


def _detectar_archivo_nuevo(excluir: set) -> str:
    """Busca el Excel más reciente del corte nuevo distinto al archivo base (10)."""
    candidatos = []
    for p in glob.glob("AUDITORIA_PRE_EXPLOSION*.xlsx"):
        abs_p = os.path.abspath(p)
        if abs_p not in excluir:
            candidatos.append(p)
    candidatos.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return candidatos[0] if candidatos else ""


def _leer_hoja_limpia(path: str, sheet: str) -> pd.DataFrame:
    raw = pd.read_excel(path, sheet_name=sheet, header=None)
    hdr_idx = None
    for idx in range(min(10, len(raw))):
        vals = [str(v).strip() for v in raw.iloc[idx] if pd.notna(v)]
        if any(v.upper() in ("MONEDA", "TICKER", "BLOQUE", "SETUP") for v in vals):
            hdr_idx = idx
            break
    if hdr_idx is None:
        return pd.read_excel(path, sheet_name=sheet)
    cols = [
        str(v).strip() if pd.notna(v) and str(v).strip() != "" else f"Col_{i}"
        for i, v in enumerate(raw.iloc[hdr_idx])
    ]
    df = raw.iloc[hdr_idx + 1 :].copy()
    df.columns = cols
    return df.dropna(how="all").reset_index(drop=True)


def _estilo_encabezado(ws, headers: list, hdr_fill, hdr_font, border) -> None:
    for ci, h in enumerate(headers, 1):
        c = ws.cell(1, ci, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center")


def _catalogar_moneda(row: pd.Series) -> str:
    tags = []
    app = float(row.get("Apariciones_n") or 0)
    gan = float(row.get("Ganadoras_n") or 0)
    prob_reb = float(row.get("Prob. Rebote %_n") if pd.notna(row.get("Prob. Rebote %_n")) else 0.5)
    pos_r = float(row.get("Pos. Rango %_n") if pd.notna(row.get("Pos. Rango %_n")) else 0.5)
    esc = str(row.get("Escaló Color") or "")
    est = str(row.get("Estructura Actual") or "")

    if app >= 20 and ("SÍ" in esc.upper() or prob_reb >= 0.75):
        tags.append("MONEDA_RESORTE")
    elif app >= 10:
        tags.append("REINCIDENTE")
    if gan >= 5:
        tags.append("GANADORA_FRECUENTE")
    if (pos_r <= 0.35) or ("PISO" in est.upper()) or ("BASE" in est.upper()):
        tags.append("EN_BASE_PISO")
    return " | ".join(tags) if tags else "OBSERVACION"


def unificar_excels(
    ruta_base_10: str = ARCHIVO_BASE_10,
    ruta_nuevo: str = "",
    ruta_salida: str = ARCHIVO_SALIDA,
) -> str:
    if not os.path.exists(ruta_base_10):
        raise FileNotFoundError(f"No se encontró el archivo base original: {ruta_base_10}")

    excluir = {os.path.abspath(ruta_base_10), os.path.abspath(ruta_salida)}
    if not ruta_nuevo:
        ruta_nuevo = _detectar_archivo_nuevo(excluir)
    if not ruta_nuevo or not os.path.exists(ruta_nuevo):
        raise FileNotFoundError("No se encontró un archivo Excel nuevo (como el 9 o 12) para acoplar.")

    log.info(f"Base intacta: {ruta_base_10}")
    log.info(f"Corte nuevo a acoplar: {ruta_nuevo}")

    # Cargar el libro original (10) sin modificar ninguna de sus hojas existentes
    wb = openpyxl.load_workbook(ruta_base_10)

    # Leer datos del archivo nuevo
    hojas_nuevo = pd.ExcelFile(ruta_nuevo).sheet_names
    df_nuevo_act = (
        _leer_hoja_limpia(ruta_nuevo, "1_PRE_EXPLOSION_ACTIVO")
        if "1_PRE_EXPLOSION_ACTIVO" in hojas_nuevo
        else pd.DataFrame()
    )
    df_nuevo_perd = (
        _leer_hoja_limpia(ruta_nuevo, "2_PERDEDORAS_CRUCE")
        if "2_PERDEDORAS_CRUCE" in hojas_nuevo
        else pd.DataFrame()
    )

    # Leer trazabilidad, ranking y registro maestro del (10) como referencia de lectura
    df_t6 = _leer_hoja_limpia(ruta_base_10, "6_TRAZABILIDAD_Y_PATRONES")
    df_r4 = _leer_hoja_limpia(ruta_base_10, "4_RANKING_MONEDAS")
    df_m3 = _leer_hoja_limpia(ruta_base_10, "3_REGISTRO_MAESTRO")

    df_t6["sym"] = df_t6["Moneda"].astype(str).str.strip().str.upper()
    df_r4["sym"] = df_r4["Moneda"].astype(str).str.strip().str.upper()
    df_m3["sym"] = df_m3["Moneda"].astype(str).str.strip().str.upper()

    # Frecuencia histórica desde 3_REGISTRO_MAESTRO
    df_m3["dt"] = pd.to_datetime(df_m3["Fecha"], errors="coerce")
    df_m3["mes"] = df_m3["dt"].dt.to_period("M").astype(str)
    freq_hist = (
        df_m3.groupby("sym")
        .agg(
            senales_hist=("sym", "count"),
            dias_unicos_hist=("Fecha", "nunique"),
            oct_2026=("mes", lambda s: (s == "2026-10").sum()),
            nov_2026=("mes", lambda s: (s == "2026-11").sum()),
            ganadoras_hist=("Estado", lambda s: s.astype(str).str.contains("GANADORA", na=False).sum()),
        )
        .reset_index()
    )

    base_339 = df_t6.merge(
        df_r4.drop(columns=["N°", "Moneda"], errors="ignore"),
        on="sym",
        how="left",
        suffixes=("", "_r4"),
    ).merge(freq_hist, on="sym", how="left")

    if not df_nuevo_act.empty and "Ticker" in df_nuevo_act.columns:
        df_nuevo_act["sym"] = df_nuevo_act["Ticker"].astype(str).str.strip().str.upper()
        cruce = df_nuevo_act.merge(base_339, on="sym", how="left", suffixes=("_nuevo", "_hist"))
    else:
        cruce = base_339.copy()
        cruce["sym"] = cruce["Moneda"].astype(str).str.strip().str.upper()

    for col in [
        "Precio Verde ($)",
        "Precio Actual ($)",
        "Subida Desde Verde (%)",
        "Var 24h (%)",
        "Apariciones",
        "Repeticiones",
        "Ganadoras",
        "Prob. Rebote %",
        "Pos. Rango %",
        "oct_2026",
        "nov_2026",
    ]:
        if col in cruce.columns:
            cruce[col + "_n"] = pd.to_numeric(cruce[col], errors="coerce")

    p_ver = cruce.get("Precio Verde ($)_n", pd.Series(np.nan, index=cruce.index))
    p_act = cruce.get("Precio Actual ($)_n", pd.Series(np.nan, index=cruce.index))
    cruce["Ret_Real_Verde_Vivo_%"] = np.where(
        (p_ver > 0) & (p_act > 0),
        (p_act - p_ver) / p_ver * 100.0,
        np.nan,
    )
    rep_n = cruce.get("Repeticiones_n", pd.Series(0, index=cruce.index)).fillna(0)
    gan_n = cruce.get("Ganadoras_n", pd.Series(0, index=cruce.index)).fillna(0)
    cruce["Conv_Real_%"] = np.where(rep_n > 0, gan_n / rep_n * 100.0, 0.0)
    cruce["Catalogo_Historico"] = cruce.apply(_catalogar_moneda, axis=1)

    prob_n = cruce.get("Prob. Rebote %_n", pd.Series(0.5, index=cruce.index)).fillna(0.5)
    app_n = cruce.get("Apariciones_n", pd.Series(1, index=cruce.index)).fillna(1)
    esc_s = cruce.get("Escaló Color", pd.Series("", index=cruce.index)).astype(str)

    score_raw = (
        np.clip(prob_n * 100.0, 0, 99) * 0.45
        + np.clip(cruce["Conv_Real_%"].fillna(0.0), 0, 100) * 0.25
        + np.where(esc_s.str.contains("SÍ", na=False), 12.0, 0.0)
        + np.where(app_n >= 20, 10.0, np.where(app_n >= 8, 6.0, 2.0))
        + np.where(cruce["Ret_Real_Verde_Vivo_%"].between(-6, 10), 8.0, 0.0)
    )
    cruce["Score_Propio_99"] = np.clip(score_raw, 10, 99).round(0).astype(int)

    # Armar Top 5 de Verde, Amarillo y Rojo a partir del cruce
    top_verde = cruce[
        (cruce["Ret_Real_Verde_Vivo_%"].notna()) & (cruce["Ret_Real_Verde_Vivo_%"] <= 8.0)
    ].sort_values(["Score_Propio_99", "Apariciones_n"], ascending=False).head(5)

    top_amarillo = cruce[
        cruce["Catalogo_Historico"].str.contains("MONEDA_RESORTE|REINCIDENTE|EN_BASE_PISO", na=False)
    ].sort_values(["Prob. Rebote %_n", "Apariciones_n"], ascending=False).head(5)

    top_rojo = cruce.sort_values(["Score_Propio_99", "Ganadoras_n"], ascending=False).head(5)

    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Crear/reemplazar únicamente hojas nuevas acopladas al final (nunca tocar las 6 originales)
    nuevas_hojas = [
        "7_RESUMEN_VER_AMA_ROJ",
        "8_CORTE_NUEVO_CRUZADO",
        "9_PERDEDORAS_NUEVO",
    ]
    for hn in nuevas_hojas:
        if hn in wb.sheetnames:
            del wb[hn]

    ws7 = wb.create_sheet("7_RESUMEN_VER_AMA_ROJ")
    headers_7 = [
        "Bloque",
        "Rank",
        "Moneda",
        "Precio Actual ($)",
        "Desde Verde (%)",
        "Apariciones",
        "Ganadoras",
        "Score / Prob. (%)",
        "Catálogo Histórico",
    ]
    _estilo_encabezado(ws7, headers_7, hdr_fill, hdr_font, border)

    r_idx = 2
    for bloque_nom, df_b in [
        ("VERDE (Prioridad)", top_verde),
        ("AMARILLO (Resorte)", top_amarillo),
        ("ROJO (Trading Día)", top_rojo),
    ]:
        for rk, (_, row) in enumerate(df_b.iterrows(), 1):
            ws7.cell(r_idx, 1, bloque_nom)
            ws7.cell(r_idx, 2, rk)
            ws7.cell(r_idx, 3, row.get("sym"))
            c_pa = ws7.cell(r_idx, 4, float(row.get("Precio Actual ($)_n") or 0.0))
            ret_v = row.get("Ret_Real_Verde_Vivo_%")
            c_ret = ws7.cell(r_idx, 5, round(float(ret_v) / 100.0, 4) if pd.notna(ret_v) else None)
            ws7.cell(r_idx, 6, int(row.get("Apariciones_n") or 0))
            ws7.cell(r_idx, 7, int(row.get("Ganadoras_n") or 0))
            ws7.cell(r_idx, 8, int(row.get("Score_Propio_99") or 50))
            ws7.cell(r_idx, 9, str(row.get("Catalogo_Historico") or ""))
            c_pa.number_format = "$#,##0.00000"
            if c_ret.value is not None:
                c_ret.number_format = "+0.00%;-0.00%;0.00%"
            for ci in range(1, 10):
                ws7.cell(r_idx, ci).font = body_font
                ws7.cell(r_idx, ci).border = border
            r_idx += 1

    ws8 = wb.create_sheet("8_CORTE_NUEVO_CRUZADO")
    headers_8 = [
        "Moneda",
        "Estado Nuevo",
        "Precio Verde ($)",
        "Precio Actual ($)",
        "Ret_Real_Verde_Vivo_%",
        "Apariciones Hist.",
        "Oct 2026",
        "Nov 2026",
        "Ganadoras Hist.",
        "Conv_Real_%",
        "Color Actual",
        "Escaló Color",
        "Prob. Rebote %",
        "Score_Propio_99",
        "Catálogo Histórico",
    ]
    _estilo_encabezado(ws8, headers_8, hdr_fill, hdr_font, border)
    for idx, (_, row) in enumerate(cruce.iterrows(), 2):
        ws8.cell(idx, 1, row.get("sym"))
        ws8.cell(idx, 2, str(row.get("Estado") or ""))
        c_pv = ws8.cell(idx, 3, float(row.get("Precio Verde ($)_n") or 0.0))
        c_pa = ws8.cell(idx, 4, float(row.get("Precio Actual ($)_n") or 0.0))
        ret_v = row.get("Ret_Real_Verde_Vivo_%")
        c_ret = ws8.cell(idx, 5, round(float(ret_v) / 100.0, 4) if pd.notna(ret_v) else None)
        ws8.cell(idx, 6, int(row.get("Apariciones_n") or 0))
        ws8.cell(idx, 7, int(row.get("oct_2026_n") or 0))
        ws8.cell(idx, 8, int(row.get("nov_2026_n") or 0))
        ws8.cell(idx, 9, int(row.get("Ganadoras_n") or 0))
        c_cv = ws8.cell(idx, 10, round(float(row.get("Conv_Real_%") or 0.0) / 100.0, 4))
        ws8.cell(idx, 11, str(row.get("Color Actual") or ""))
        ws8.cell(idx, 12, str(row.get("Escaló Color") or ""))
        pr_v = row.get("Prob. Rebote %_n")
        c_pr = ws8.cell(idx, 13, float(pr_v) if pd.notna(pr_v) else 0.5)
        ws8.cell(idx, 14, int(row.get("Score_Propio_99") or 50))
        ws8.cell(idx, 15, str(row.get("Catalogo_Historico") or ""))

        c_pv.number_format = "$#,##0.00000"
        c_pa.number_format = "$#,##0.00000"
        if c_ret.value is not None:
            c_ret.number_format = "+0.00%;-0.00%;0.00%"
        c_cv.number_format = "0.0%"
        c_pr.number_format = "0.0%"
        for ci in range(1, 16):
            ws8.cell(idx, ci).font = body_font
            ws8.cell(idx, ci).border = border

    ws9 = wb.create_sheet("9_PERDEDORAS_NUEVO")
    if not df_nuevo_perd.empty:
        cols_p = list(df_nuevo_perd.columns)
        _estilo_encabezado(ws9, cols_p, hdr_fill, hdr_font, border)
        for idx, (_, row) in enumerate(df_nuevo_perd.iterrows(), 2):
            for ci, col_n in enumerate(cols_p, 1):
                val = row.get(col_n)
                c = ws9.cell(idx, ci, None if pd.isna(val) else val)
                c.font = body_font
                c.border = border

    for ws in [ws7, ws8, ws9]:
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            ws.column_dimensions[letter].width = 19

    wb.save(ruta_salida)
    log.info(f"Archivo unificado guardado en: {ruta_salida}")
    return ruta_salida


def main():
    ts = datetime.now(TZ_ART).strftime("%Y-%m-%d %H:%M:%S ART")
    log.info(f"Iniciando unificación de Excel ({ts})...")
    out = unificar_excels()
    log.info(f"Listo: {out}")


if __name__ == "__main__":
    main()
