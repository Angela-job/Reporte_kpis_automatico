import os
import unicodedata
from datetime import datetime

import pandas as pd
import matplotlib.pyplot as plt
from fpdf import FPDF

# CONFIGURACIÓN
# ======================================================
class Config:
    report_dir   = "reportes"
    img_dir      = "temp_images"
    excel_input  = "Bases_datos_Inti.xlsx"   
    excel_file   = "reporte_kpis.xlsx"
    pdf_file     = "reporte_kpis.pdf"

    @staticmethod
    def setup():
        os.makedirs(Config.report_dir, exist_ok=True)
        os.makedirs(Config.img_dir, exist_ok=True)

# UTILIDADES
# ======================================================
def _strip_accents(text: str) -> str:
    return ''.join(c for c in unicodedata.normalize('NFD', text)
                   if unicodedata.category(c) != 'Mn')

def normalize_col(col: str) -> str:
    c = str(col).strip().lower()
    c = _strip_accents(c)
    # Reemplazos comunes
    for ch in ['  ', '   ', '-', '/', '\\', '.', ',', ';', ':', '\n', '\t']:
        c = c.replace(ch, ' ')
    c = '_'.join(c.split())
    return c

def ensure_numeric(series: pd.Series, default=0):
    return pd.to_numeric(series, errors='coerce').fillna(default)

def spanish_month_year(ts: pd.Timestamp) -> str:
    meses = ["enero","febrero","marzo","abril","mayo","junio",
             "julio","agosto","septiembre","octubre","noviembre","diciembre"]
    return f"{meses[ts.month-1].capitalize()} {ts.year}"

# CARGA Y LIMPIEZA DE DATOS
# ======================================================
def cargar_datos():
    # Lee hojas
    try:
        df_ventas = pd.read_excel(Config.excel_input, sheet_name="Bases de Datos")
    except Exception as e:
        raise RuntimeError(f"No pude leer la hoja 'Bases de Datos': {e}")

    try:
        df_productos = pd.read_excel(Config.excel_input, sheet_name="Lista de Productos")
    except Exception:
        # Si no está, seguimos solo con ventas
        df_productos = pd.DataFrame()

  
    df_ventas["Fecha_Venta"] = pd.to_datetime(df_ventas["Fecha_Venta"]).dt.date

    # Normaliza nombres de columnas
    df_ventas.columns = [normalize_col(c) for c in df_ventas.columns]
    df_productos.columns = [normalize_col(c) for c in df_productos.columns]

    # Mapea columnas esperadas a sinónimos aceptados
    expected = {
        "fecha_venta":   ["fecha_venta","fecha","fecha_de_venta","fecha venta"],
        "region":        ["region","zona"],
        "vendedor":      ["vendedor","asesor","comercial"],
        "id_producto":   ["id_producto","id","idproducto","codigo_producto","codigo"],
        "producto":      ["producto","nombre_producto","item"],
        "categoria":     ["categoria","rubro","linea"],
        "cantidad":      ["cantidad","unidades","cant"],
        "metodo_pago":   ["metodo_pago","medio_pago","pago","forma_pago","metodo de pago"],
        "precio_compra": ["precio_compra","costo_unitario","costo","precio de compra","precio_compra_unit"],
        "precio_venta":  ["precio_venta","precio","precio de venta","precio_venta_unit"]
    }

    # Construye renombrado robusto
    rename_map = {}
    cols_set = set(df_ventas.columns)
    for canonical, aliases in expected.items():
        found = None
        for alias in aliases:
            alias_n = normalize_col(alias)
            if alias_n in cols_set:
                found = alias_n
                break
        if found is not None and found != canonical:
            rename_map[found] = canonical

    df_ventas = df_ventas.rename(columns=rename_map)

    # Validación de columnas mínimas
    missing = [c for c in ["fecha_venta","cantidad","precio_venta","precio_compra"] if c not in df_ventas.columns]
    if missing:
        raise RuntimeError(f"Faltan columnas obligatorias en 'Bases de Datos': {missing}\n"
                           f"Columnas detectadas: {list(df_ventas.columns)}")

    # Tipos correctos
    df_ventas["fecha_venta"] = pd.to_datetime(df_ventas["fecha_venta"], errors="coerce")
    if df_ventas["fecha_venta"].isna().all():
        raise RuntimeError("No pude parsear 'fecha_venta' a fechas. Revisa el formato en Excel.")

    # Asegura numéricos
    df_ventas["cantidad"]      = ensure_numeric(df_ventas.get("cantidad", 0))
    df_ventas["precio_venta"]  = ensure_numeric(df_ventas.get("precio_venta", 0))
    df_ventas["precio_compra"] = ensure_numeric(df_ventas.get("precio_compra", 0))

    # Calculadas
    df_ventas["ingresos"]    = df_ventas["cantidad"] * df_ventas["precio_venta"]
    df_ventas["costo_total"] = df_ventas["cantidad"] * df_ventas["precio_compra"]
    df_ventas["ganancia"]    = df_ventas["ingresos"] - df_ventas["costo_total"]
    # ROI a nivel fila (evita división por cero)
    df_ventas["roi"] = (df_ventas["ganancia"] / df_ventas["costo_total"].replace(0, pd.NA)).fillna(0)

    # Orden sugerido de columnas para exportar
    preferred_order = [
        "fecha_venta","region","vendedor","id_producto","producto","categoria",
        "cantidad","metodo_pago","precio_compra","precio_venta","ingresos","costo_total","ganancia","roi"
    ]
    cols_sorted = [c for c in preferred_order if c in df_ventas.columns] + \
                  [c for c in df_ventas.columns if c not in preferred_order]
    df_ventas = df_ventas[cols_sorted]

    return df_ventas, df_productos

# KPIs MENSUALES
# ======================================================
def calcular_kpis_mensuales(df: pd.DataFrame):
    # Resample por mes usando fecha_venta
    dfm = df.set_index("fecha_venta").resample("M").agg({
        "ingresos": "sum",
        "costo_total": "sum",
        "ganancia": "sum",
        "cantidad": "sum"
    })
    # Derivados
    dfm["roi"] = (dfm["ganancia"] / dfm["costo_total"].replace(0, pd.NA)).fillna(0)
    dfm["ticket_promedio"] = (dfm["ingresos"] / dfm["cantidad"].replace(0, pd.NA)).fillna(0)
    dfm["crecimiento_ventas"] = dfm["ingresos"].pct_change().fillna(0) * 100
    dfm.index.name = "mes"

    return dfm

# GRÁFICOS
# ======================================================
def guardar_fig(path):
    plt.tight_layout()
    plt.savefig(path, bbox_inches="tight", dpi=110)
    plt.close()

def generar_graficos(df: pd.DataFrame, dfm: pd.DataFrame):
    rutas = []

    # Ventas mensuales
    plt.figure(figsize=(10, 5))
    meses_labels = [spanish_month_year(m) for m in dfm.index]
    plt.bar(meses_labels, dfm["ingresos"])
    plt.title("Ventas mensuales (Ingresos)")
    plt.xlabel("Mes")
    plt.ylabel("Ingresos")
    plt.xticks(rotation=45, ha="right")
    path = os.path.join(Config.img_dir, "ventas_mensuales.png")
    guardar_fig(path)
    rutas.append(path)


    # ROI mensual
    plt.figure(figsize=(10, 5))
    dfm["roi"].plot(kind="line", marker="o")
    plt.title("ROI mensual")
    plt.xlabel("Mes")
    plt.ylabel("ROI")
    path = os.path.join(Config.img_dir, "roi_mensual.png")
    guardar_fig(path); rutas.append(path)

    # Ticket promedio
    plt.figure(figsize=(10, 5))
    dfm["ticket_promedio"].plot(kind="line", marker="o")
    plt.title("Ticket promedio mensual")
    plt.xlabel("Mes")
    plt.ylabel("Ticket promedio")
    path = os.path.join(Config.img_dir, "ticket_promedio.png")
    guardar_fig(path); rutas.append(path)

    # Ventas por región (si existe)
    if "region" in df.columns:
        ventas_region = df.groupby("region")["ingresos"].sum().sort_values(ascending=False)
        plt.figure(figsize=(9, 5))
        ventas_region.plot(kind="bar")
        plt.title("Ventas por región")
        plt.xlabel("Región")
        plt.ylabel("Ingresos")
        path = os.path.join(Config.img_dir, "ventas_region.png")
        guardar_fig(path); rutas.append(path)

    # Ventas por categoría (si existe)
    if "categoria" in df.columns:
        ventas_categoria = df.groupby("categoria")["ingresos"].sum().sort_values(ascending=False)
        plt.figure(figsize=(9, 5))
        ventas_categoria.plot(kind="bar")
        plt.title("Ventas por categoría")
        plt.xlabel("Categoría")
        plt.ylabel("Ingresos")
        path = os.path.join(Config.img_dir, "ventas_categoria.png")
        guardar_fig(path); rutas.append(path)

    # Top 10 vendedores (si existe)
    if "vendedor" in df.columns:
        ventas_vendedor = df.groupby("vendedor")["ingresos"].sum().sort_values(ascending=False).head(10)
        plt.figure(figsize=(10, 5))
        ventas_vendedor.plot(kind="bar")
        plt.title("Top 10 vendedores por ingresos")
        plt.xlabel("Vendedor")
        plt.ylabel("Ingresos")
        path = os.path.join(Config.img_dir, "ventas_vendedor.png")
        guardar_fig(path); rutas.append(path)

    return rutas

# EXCEL
# ======================================================
def generar_excel(df: pd.DataFrame, dfm: pd.DataFrame, graficos_paths):
    ruta_salida = os.path.join(Config.report_dir, Config.excel_file)
    with pd.ExcelWriter(ruta_salida, engine="xlsxwriter", datetime_format="dd/mm/yyyy") as writer:
        # Hoja Datos Ventas
        df.to_excel(writer, sheet_name="Datos Ventas", index=False)
        ws_datos = writer.sheets["Datos Ventas"]
        wb = writer.book

        # Formato fecha para ocultar hora en Excel
        date_fmt = wb.add_format({"num_format": "dd/mm/yyyy"})
        # Encuentra columna de fecha_venta y aplícale formato
        if "fecha_venta" in df.columns:
            col_idx = list(df.columns).index("fecha_venta")
            # set_column(col_first, col_last, cell_format)
            ws_datos.set_column(col_idx, col_idx, 12, date_fmt)

        # Hoja KPIs Mensuales
        dfm_out = dfm.copy()
        dfm_out.reset_index(inplace=True)  # lleva el índice 'mes' a columna
        dfm_out.to_excel(writer, sheet_name="KPIs Mensuales", index=False)

        # Hoja Resumen
        ws = wb.add_worksheet("Resumen")
        title = wb.add_format({"bold": True, "font_size": 14, "align": "center", "valign": "vcenter"})
        kpi_lbl = wb.add_format({"bold": True, "align": "right"})
        num_money = wb.add_format({"num_format": "$#,##0"})
        num_pct   = wb.add_format({"num_format": "0.00%"})
        num_money2= wb.add_format({"num_format": "$#,##0.00"})
        num_pct2  = wb.add_format({"num_format": "0.00%"})

        ws.merge_range("A1:D1", "Reporte de KPIs - Resumen Ejecutivo", title)
        ws.write("A3", "Fecha del reporte:", kpi_lbl)
        ws.write("B3", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))

        # Último mes
        if not dfm.empty:
            ultimo_mes = dfm.index[-1]
            datos = dfm.loc[ultimo_mes]
            ws.write("A5", "KPIs del último mes:", kpi_lbl)
            ws.write("A6", "Mes:", kpi_lbl); ws.write("B6", spanish_month_year(ultimo_mes))

            fila = 7
            ws.write(f"A{fila}", "Ingresos:", kpi_lbl);            ws.write(f"B{fila}", float(datos["ingresos"]), num_money); fila += 1
            ws.write(f"A{fila}", "Costos:", kpi_lbl);              ws.write(f"B{fila}", float(datos["costo_total"]), num_money); fila += 1
            ws.write(f"A{fila}", "Ganancia:", kpi_lbl);            ws.write(f"B{fila}", float(datos["ganancia"]), num_money); fila += 1
            ws.write(f"A{fila}", "ROI:", kpi_lbl);                 ws.write(f"B{fila}", float(datos["roi"]), num_pct2); fila += 1
            ws.write(f"A{fila}", "Ticket Promedio:", kpi_lbl);     ws.write(f"B{fila}", float(datos["ticket_promedio"]), num_money2); fila += 1
            ws.write(f"A{fila}", "Crecimiento Ventas:", kpi_lbl);  ws.write(f"B{fila}", float(datos["crecimiento_ventas"]/100), num_pct); fila += 1

        # Inserta algunos gráficos
        row_img = 4
        col_img = 3
        for i, img in enumerate(graficos_paths[:4]):  # 4 imágenes principales
            ws.insert_image(row_img + i*15, col_img, img, {"x_scale": 0.7, "y_scale": 0.7})

        # Anchos
        ws.set_column("A:A", 26)
        ws.set_column("B:B", 18)

    print(f" Reporte Excel generado: {ruta_salida}")

# PDF
# ======================================================
class PDF(FPDF):
    def header(self):
        self.set_font("Arial", "B", 12)
        self.cell(0, 10, "Reporte de KPIs - Análisis Mensual", 0, 1, "C")
        self.ln(3)

    def footer(self):
        self.set_y(-15)
        self.set_font("Arial", "I", 8)
        self.cell(0, 10, f"Página {self.page_no()}", 0, 0, "C")

def generar_pdf(dfm: pd.DataFrame, graficos_paths):
    ruta_pdf = os.path.join(Config.report_dir, Config.pdf_file)
    pdf = PDF()
    pdf.add_page()

    pdf.set_font("Arial", "B", 16)
    pdf.cell(0, 10, "Resumen Ejecutivo de KPIs", 0, 1, "C")
    pdf.ln(4)

    pdf.set_font("Arial", "", 11)
    pdf.cell(0, 8, f"Fecha del reporte: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}", 0, 1)
    pdf.ln(2)

    if not dfm.empty:
        ultimo_mes = dfm.index[-1]
        datos = dfm.loc[ultimo_mes]

        pdf.set_font("Arial", "B", 12)
        pdf.cell(0, 8, f"KPIs para {spanish_month_year(ultimo_mes)}:", 0, 1)
        pdf.ln(1)

        col_w = 90
        row_h = 8
        pdf.set_font("Arial", "B", 11)
        pdf.set_fill_color(200, 220, 255)
        pdf.cell(col_w, row_h, "KPI", 1, 0, "C", True)
        pdf.cell(col_w, row_h, "Valor", 1, 1, "C", True)

        pdf.set_font("Arial", "", 11)
        kpis = [
            ("Ingresos",            f"${datos['ingresos']:,.2f}"),
            ("Costos",              f"${datos['costo_total']:,.2f}"),
            ("Ganancia",            f"${datos['ganancia']:,.2f}"),
            ("ROI",                 f"{datos['roi']*100:,.2f}%"),
            ("Ticket Promedio",     f"${datos['ticket_promedio']:,.2f}"),
            ("Crecimiento Ventas",  f"{datos['crecimiento_ventas']:,.2f}%"),
        ]
        for k, v in kpis:
            pdf.cell(col_w, row_h, k, 1)
            pdf.cell(col_w, row_h, v, 1, 1, "R")

    pdf.ln(6)
    pdf.set_font("Arial", "B", 12)
    pdf.cell(0, 8, "Gráficos", 0, 1)
    pdf.ln(2)

    for img in graficos_paths:
        try:
            pdf.image(img, x=10, w=190)  # ajusta ancho a página
            pdf.ln(4)
        except Exception:
            # Si alguna imagen falla, continúa
            continue

    pdf.output(ruta_pdf)
    print(f" Reporte PDF generado: {ruta_pdf}")

# MAIN
# ======================================================
def main():
    Config.setup()
    print("Cargando datos...")
    df_ventas, df_productos = cargar_datos()

    print("Calculando KPIs mensuales...")
    dfm = calcular_kpis_mensuales(df_ventas)

    print("Generando gráficos...")
    graficos = generar_graficos(df_ventas, dfm)

    print("Generando Excel...")
    generar_excel(df_ventas, dfm, graficos)

    print("Generando PDF...")
    generar_pdf(dfm, graficos)

    print(" Proceso completado. ")

if __name__ == "__main__":
    main()