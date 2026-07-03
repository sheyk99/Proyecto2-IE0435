# =============================
# Herramientas de salida a Excel con gráficas nativas
#   - export_excel : datos (e históricos + predicción) con gráfico de líneas
#   - stats_excel  : valores estadísticos + gráfico de barras y distribución
# Ambas operan sobre el DataFrame global `dtf` (índice temporal, columnas MW/MW_P).
# =============================

import os
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference

# Carpeta de salida (se crea si no existe)
OUT_DIR = "results"

# Variable global opcional que predict_data puede rellenar con su pronóstico.
# Estructura esperada: DataFrame con columnas ["ds", "yhat"].
last_forecast = None

# ---------- estilos reutilizables ----------
_HEAD_FILL = PatternFill("solid", start_color="1F4E78")
_HEAD_FONT = Font(bold=True, color="FFFFFF", name="Arial")
_BODY_FONT = Font(name="Arial")
_THIN = Side(style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill, cell.font = _HEAD_FILL, _HEAD_FONT
        cell.alignment = Alignment(horizontal="center")
        cell.border = _BORDER


def _autosize(ws):
    for col in ws.columns:
        width = max((len(str(c.value)) for c in col if c.value is not None), default=10)
        ws.column_dimensions[col[0].column_letter].width = min(width + 2, 28)


def _ensure_dir(filename):
    os.makedirs(OUT_DIR, exist_ok=True)
    return os.path.join(OUT_DIR, filename)


def _safe_resample(df, freq):
    """Agrega por frecuencia tolerando alias de pandas (H vs h según versión)."""
    try:
        return df.resample(freq).mean()
    except ValueError:
        alt = freq.lower() if freq.isupper() else freq.upper()
        return df.resample(alt).mean()


# =============================================================
# 1) Herramienta de VISUALIZACIÓN -> export_excel
# =============================================================
def export_excel(columns=None, start_date=None, end_date=None,
                 resample="H", include_forecast=True, filename="visualizacion.xlsx"):
    """
    Exporta los datos (y la predicción, si existe) a un .xlsx con gráficos nativos de Excel.
    - columns: lista de columnas a exportar. None = todas.
    - start_date / end_date: filtro de rango (YYYY-MM-DD), opcional.
    - resample: frecuencia de agregación para que el gráfico sea legible
                ("15min" sin agregar, "H" horario, "D" diario). Default "H".
    - include_forecast: si True y existe last_forecast, agrega hoja de predicción.
    """
    try:
        if "dtf" not in globals():
            return "Error: no hay datos cargados. Usa load_csv primero."

        df = dtf.copy()
        if columns:
            cols = [c for c in columns if c in df.columns]
            if not cols:
                return f"Error: columnas {columns} no existen. Disponibles: {list(df.columns)}"
            df = df[cols]
        if start_date and end_date:
            df = df.loc[start_date:end_date]
        elif start_date:
            df = df.loc[start_date]

        # Aviso si el filtro de fechas dejó el DataFrame vacío (evita Excel en blanco)
        if df.empty:
            return (f"No hay datos en el rango solicitado (inicio={start_date}, fin={end_date}). "
                    f"El archivo cubre del {dtf.index.min():%Y-%m-%d} al {dtf.index.max():%Y-%m-%d}. "
                    f"Pide un rango dentro de esas fechas (por ejemplo, incluye el año correcto).")

        # Agregación para legibilidad del gráfico
        if resample and resample != "15min":
            df = _safe_resample(df, resample)
        df = df.reset_index()
        df.columns = [str(c) for c in df.columns]
        date_col = df.columns[0]
        df[date_col] = df[date_col].astype(str)

        path = _ensure_dir(filename)
        wb = Workbook()
        ws = wb.active
        ws.title = "Datos"

        # Volcado de datos
        ws.append(list(df.columns))
        _style_header(ws, 1, len(df.columns))
        for row in df.itertuples(index=False):
            ws.append(list(row))
        for r in ws.iter_rows(min_row=2):
            for cell in r:
                cell.font = _BODY_FONT
        _autosize(ws)

        # Gráfico de líneas nativo
        chart = LineChart()
        chart.title = f"Demanda eléctrica ({resample})"
        chart.y_axis.title = "MW"
        chart.x_axis.title = "Fecha/Hora"
        chart.height, chart.width = 10, 24
        data_ref = Reference(ws, min_col=2, max_col=len(df.columns),
                             min_row=1, max_row=ws.max_row)
        cats = Reference(ws, min_col=1, min_row=2, max_row=ws.max_row)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats)
        ws.add_chart(chart, f"{chr(65 + len(df.columns) + 1)}2")

        # Hoja de predicción (si predict_data dejó un pronóstico)
        msg_pred = ""
        if include_forecast and isinstance(last_forecast, pd.DataFrame) and not last_forecast.empty:
            wp = wb.create_sheet("Prediccion")
            fc = last_forecast.copy()
            fc.columns = ["Fecha", "Prediccion"]
            fc["Fecha"] = fc["Fecha"].astype(str)
            wp.append(["Fecha", "Prediccion"])
            _style_header(wp, 1, 2)
            for row in fc.itertuples(index=False):
                wp.append(list(row))
            _autosize(wp)
            ch2 = LineChart()
            ch2.title = "Predicción de demanda"
            ch2.y_axis.title, ch2.x_axis.title = "MW", "Fecha"
            ch2.height, ch2.width = 10, 24
            d2 = Reference(wp, min_col=2, min_row=1, max_row=wp.max_row)
            c2 = Reference(wp, min_col=1, min_row=2, max_row=wp.max_row)
            ch2.add_data(d2, titles_from_data=True)
            ch2.set_categories(c2)
            wp.add_chart(ch2, "D2")
            msg_pred = " y hoja de predicción"

        wb.save(path)
        return f"Excel de visualización generado en '{path}' con gráfico de líneas{msg_pred}."
    except Exception as e:
        return f"Error en export_excel: {e}"


tool_export_excel = {
  'type': 'function',
  'function': {
    'name': 'export_excel',
    'description': 'Exporta los datos y la predicción a un archivo Excel con gráficos nativos.',
    'parameters': {
      'type': 'object',
      'properties': {
        'columns': {'type': 'array', 'items': {'type': 'string'},
                    'description': 'Columnas a exportar. Vacío = todas.'},
        'start_date': {'type': 'string', 'description': 'Fecha inicio YYYY-MM-DD (opcional)'},
        'end_date': {'type': 'string', 'description': 'Fecha fin YYYY-MM-DD (opcional)'},
        'resample': {'type': 'string', 'description': 'Agregación: 15min, H (horario) o D (diario)'},
        'include_forecast': {'type': 'boolean', 'description': 'Incluir hoja de predicción si existe'}
      }
    }
  }
}


# =============================================================
# 2) Herramienta de ESTADÍSTICAS -> stats_excel
# =============================================================
def stats_excel(columns=None, bins=20, filename="estadisticas.xlsx"):
    """
    Calcula valores estadísticos de las columnas y los exporta a Excel con gráficos.
    Usa fórmulas de Excel (AVERAGE, STDEV.P, SKEW, KURT, ...) para que sean dinámicas,
    más un gráfico de barras comparativo y una distribución de frecuencias.
    - columns: columnas numéricas a analizar. None = todas las numéricas.
    - bins: número de intervalos para la distribución de frecuencias.
    """
    try:
        if "dtf" not in globals():
            return "Error: no hay datos cargados. Usa load_csv primero."

        df = dtf.select_dtypes("number").copy()
        if columns:
            cols = [c for c in columns if c in df.columns]
            if not cols:
                return f"Error: columnas {columns} no existen. Disponibles: {list(df.columns)}"
            df = df[cols]
        if df.empty:
            return "Error: no hay columnas numéricas para analizar."

        path = _ensure_dir(filename)
        wb = Workbook()

        # --- Hoja oculta con los datos crudos (para que las fórmulas referencien) ---
        wd = wb.active
        wd.title = "Datos"
        wd.append(list(df.columns))
        for row in df.itertuples(index=False):
            wd.append(list(row))
        nrows = wd.max_row  # incluye encabezado
        wd.sheet_state = "hidden"

        # --- Hoja de estadísticas con fórmulas ---
        ws = wb.create_sheet("Estadisticas", 0)
        metrics = [
            ("N (conteo)",      lambda col: f"=COUNT(Datos!{col}2:{col}{nrows})"),
            ("Media",           lambda col: f"=AVERAGE(Datos!{col}2:{col}{nrows})"),
            ("Desv. estándar",  lambda col: f"=STDEVP(Datos!{col}2:{col}{nrows})"),
            ("Mínimo",          lambda col: f"=MIN(Datos!{col}2:{col}{nrows})"),
            ("Q1 (25%)",        lambda col: f"=QUARTILE(Datos!{col}2:{col}{nrows},1)"),
            ("Mediana",         lambda col: f"=MEDIAN(Datos!{col}2:{col}{nrows})"),
            ("Q3 (75%)",        lambda col: f"=QUARTILE(Datos!{col}2:{col}{nrows},3)"),
            ("Máximo",          lambda col: f"=MAX(Datos!{col}2:{col}{nrows})"),
            ("Asimetría",       lambda col: f"=SKEW(Datos!{col}2:{col}{nrows})"),
            ("Curtosis",        lambda col: f"=KURT(Datos!{col}2:{col}{nrows})"),
            ("Coef. variación", lambda col: f"=STDEVP(Datos!{col}2:{col}{nrows})/AVERAGE(Datos!{col}2:{col}{nrows})"),
        ]
        ws.append(["Estadístico"] + list(df.columns))
        _style_header(ws, 1, len(df.columns) + 1)
        from openpyxl.utils import get_column_letter
        col_letters = [get_column_letter(i + 1) for i in range(len(df.columns))]
        for name, fml in metrics:
            ws.append([name] + [fml(col_letters[j]) for j in range(len(df.columns))])
        for r in ws.iter_rows(min_row=2):
            r[0].font = Font(bold=True, name="Arial")
            for cell in r[1:]:
                cell.font, cell.number_format = _BODY_FONT, "#,##0.00"
        _autosize(ws)

        # Gráfico de barras: media por columna (fila "Media" = fila 3)
        bar = BarChart()
        bar.title = "Media por variable"
        bar.y_axis.title = "MW"
        bar.height, bar.width = 8, 14
        ref = Reference(ws, min_col=2, max_col=len(df.columns) + 1, min_row=3, max_row=3)
        cats = Reference(ws, min_col=2, max_col=len(df.columns) + 1, min_row=1, max_row=1)
        bar.add_data(ref, from_rows=True, titles_from_data=False)
        bar.set_categories(cats)
        ws.add_chart(bar, "A14")

        # --- Hoja de distribución de frecuencias (primera columna) ---
        wf = wb.create_sheet("Distribucion")
        target = df.columns[0]
        counts, edges = pd.cut(df[target].dropna(), bins=bins, retbins=True)
        freq = counts.value_counts(sort=False)
        wf.append(["Intervalo", f"Frecuencia ({target})"])
        _style_header(wf, 1, 2)
        for interval, f in freq.items():
            wf.append([f"{interval.left:.0f}–{interval.right:.0f}", int(f)])
        _autosize(wf)
        hist = BarChart()
        hist.title = f"Distribución de {target}"
        hist.y_axis.title, hist.x_axis.title = "Frecuencia", target
        hist.height, hist.width = 10, 20
        hist.gapWidth = 20
        d = Reference(wf, min_col=2, min_row=1, max_row=wf.max_row)
        c = Reference(wf, min_col=1, min_row=2, max_row=wf.max_row)
        hist.add_data(d, titles_from_data=True)
        hist.set_categories(c)
        wf.add_chart(hist, "D2")

        wb.save(path)
        return (f"Excel de estadísticas generado en '{path}' con tabla de métricas, "
                f"gráfico de medias y distribución de '{target}'. "
                f"Ábrelo en Excel/LibreOffice para que las fórmulas se calculen.")
    except Exception as e:
        return f"Error en stats_excel: {e}"


tool_stats_excel = {
  'type': 'function',
  'function': {
    'name': 'stats_excel',
    'description': 'Calcula valores estadísticos de los datos y los exporta a Excel con gráficos.',
    'parameters': {
      'type': 'object',
      'properties': {
        'columns': {'type': 'array', 'items': {'type': 'string'},
                    'description': 'Columnas numéricas a analizar. Vacío = todas.'},
        'bins': {'type': 'integer', 'description': 'Número de intervalos para la distribución'}
      }
    }
  }
}