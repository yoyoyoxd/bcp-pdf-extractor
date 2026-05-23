"""
xtrae — Parser BCP v2
Formato real BCP: texto plano, fecha DD-MM, montos con sufijo '-' para débitos
Soporta: Estado de Cuenta Corriente y Ahorro (formato 2024-2026)
"""

import pdfplumber
import pandas as pd
import re
from pathlib import Path
from datetime import datetime
import io


# ─────────────────────────────────────────────
# CATEGORIZACIÓN AUTOMÁTICA
# ─────────────────────────────────────────────

CATEGORIAS = {
    "Ingreso": [
        "DE COMPANIA", "ABONO", "DEPOSITO", "PAGO RECIBIDO",
        "TRAN.CTAS.TERC", "TRAN.CEL", "Pago YAPE de", "ABON YAPE",
        "TRANSFERENCIA RECIBIDA", "CREDITO", "DEP.", "ABONO SUELDO",
        "CTS", "GRATIFICACION", "HABERES"
    ],
    "Comisión bancaria": [
        "COM.OP", "COMISION", "MANTENIMIENTO", "PORTES",
        "COSTO", "COM MANT", "COBRO", "CARGO AUTO"
    ],
    "Impuesto ITF": [
        "IMPUESTO ITF", "ITF"
    ],
    "Transferencia saliente": [
        "TRAN.CTAS.TERC.HK", "TRAN.CEL.BM", "YAPE ENV",
        "PAGO INTERBANCARIO", "CCI", "PLIN", "LUKITA"
    ],
    "Pago proveedor": [
        "PAGO A ", "PAGO PROVEEDOR", "FACTURA", "BOLETA"
    ],
    "Tarjeta crédito": [
        "PAGO TC", "CARGO TC", "VISA", "MASTERCARD"
    ],
    "Impuesto SUNAT": [
        "SUNAT", "TRIBUTO", "IGV", "RENTA", "ONP", "ESSALUD", "AFP"
    ],
    "Préstamo": [
        "PRESTAMO", "CUOTA PREST", "CREDITO BCP", "FINANC"
    ],
}


def categorizar(descripcion: str) -> str:
    d = descripcion.upper()
    for categoria, keywords in CATEGORIAS.items():
        if any(kw.upper() in d for kw in keywords):
            return categoria
    return "Otro"


# ─────────────────────────────────────────────
# PREPROCESAMIENTO DEL PDF
# ─────────────────────────────────────────────

def quitar_prefijo_bop(pdf_path: str) -> bytes:
    """El BCP agrega $BOP$ antes del PDF real. Lo eliminamos."""
    with open(pdf_path, "rb") as f:
        contenido = f.read()
    inicio = contenido.find(b"%PDF")
    return contenido[inicio:] if inicio != -1 else contenido


def detectar_periodo(texto: str) -> tuple[str, str, int]:
    """Extrae el año del período del estado de cuenta."""
    patron = re.search(r"DEL\s*(\d{2}/\d{2}/(\d{4}))AL", texto.upper().replace(" ", ""))
    if patron:
        return patron.group(2)  # año como string
    return str(datetime.now().year)


# ─────────────────────────────────────────────
# PARSER PRINCIPAL
# ─────────────────────────────────────────────

# Patrón de línea de movimiento BCP:
# DD-MM  DESCRIPCION ... MONTO[-]  SALDO
PATRON_LINEA = re.compile(
    r"^(\d{2}-\d{2})\s+"          # Fecha DD-MM
    r"(.+?)\s+"                    # Descripción (lazy)
    r"([\d,]+\.\d{2}-?)\s+"       # Monto (con - opcional = débito)
    r"([\d,]+\.\d{2})\s*$"        # Saldo
)

# Patrón alternativo para líneas sin saldo explícito (ITF, comisiones pequeñas)
PATRON_LINEA_SIMPLE = re.compile(
    r"^(\d{2}-\d{2})\s+"
    r"(.+?)\s+"
    r"([\d,]+\.\d{2}-?)\s*$"
)


def limpiar_monto(texto: str) -> tuple[float, str]:
    """
    Convierte '1,234.56-' → (1234.56, 'debito')
    Convierte '1,234.56'  → (1234.56, 'credito')
    """
    es_debito = texto.strip().endswith("-")
    limpio = texto.replace(",", "").replace("-", "").strip()
    try:
        return float(limpio), "debito" if es_debito else "credito"
    except ValueError:
        return 0.0, "desconocido"


def parsear_pagina(texto: str, año: str) -> list[dict]:
    """Parsea los movimientos de una página."""
    movimientos = []
    lineas = texto.split("\n")

    for linea in lineas:
        linea = linea.strip()

        # Intentar patrón completo (fecha + descripción + monto + saldo)
        m = PATRON_LINEA.match(linea)
        if m:
            fecha_str, descripcion, monto_str, saldo_str = m.groups()
            monto, tipo = limpiar_monto(monto_str)
            saldo, _ = limpiar_monto(saldo_str)

            debito = -monto if tipo == "debito" else 0.0   # negativo para cuadrar con saldo
            credito = monto if tipo == "credito" else 0.0

            # Convertir fecha DD-MM a DD/MM/YYYY
            dd, mm = fecha_str.split("-")
            fecha_completa = f"{dd}/{mm}/{año}"

            movimientos.append({
                "Fecha": fecha_completa,
                "Descripción": descripcion.strip(),
                "Débito": debito,
                "Crédito": credito,
                "Saldo": saldo,
                "Categoría": categorizar(descripcion),
            })
            continue

        # Patrón simple (sin saldo — ej: ITF con monto muy pequeño)
        m2 = PATRON_LINEA_SIMPLE.match(linea)
        if m2:
            fecha_str, descripcion, monto_str = m2.groups()
            monto, tipo = limpiar_monto(monto_str)

            debito = -monto if tipo == "debito" else 0.0   # negativo para cuadrar con saldo
            credito = monto if tipo == "credito" else 0.0

            dd, mm = fecha_str.split("-")
            fecha_completa = f"{dd}/{mm}/{año}"

            movimientos.append({
                "Fecha": fecha_completa,
                "Descripción": descripcion.strip(),
                "Débito": debito,
                "Crédito": credito,
                "Saldo": 0.0,
                "Categoría": categorizar(descripcion),
            })

    return movimientos


# ─────────────────────────────────────────────
# DASHBOARD EXCEL
# ─────────────────────────────────────────────

from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter


AZUL      = "1A56DB"
VERDE     = "057A55"
ROJO      = "B91C1C"
GRIS_OSC  = "374151"
GRIS_CLAR = "F3F4F6"
BLANCO    = "FFFFFF"


def _estilo_celda(ws, fila, col, valor, negrita=False, fondo=None,
                  fuente_color=BLANCO, alineacion="center", formato=None):
    c = ws.cell(row=fila, column=col, value=valor)
    c.font = Font(bold=negrita, color=fuente_color,
                  name="Calibri", size=11)
    c.alignment = Alignment(horizontal=alineacion, vertical="center")
    if fondo:
        c.fill = PatternFill("solid", fgColor=fondo)
    if formato:
        c.number_format = formato
    return c


def _agregar_dashboard(wb, df, resumen_df, total_debito, total_credito):
    """Crea hoja Dashboard con KPIs, gráficos de barras horizontales, torta y línea de saldo."""

    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False

    # Anchos de columna (A=margen, B..J=contenido, K=margen)
    anchos = {1:2, 2:18, 3:16, 4:16, 5:16, 6:16, 7:16, 8:16, 9:16, 10:16, 11:2}
    for col, ancho in anchos.items():
        ws.column_dimensions[get_column_letter(col)].width = ancho
    for fila in range(1, 70):
        ws.row_dimensions[fila].height = 20

    # ── TÍTULO ──────────────────────────────────────────────────────
    ws.merge_cells("B1:J2")
    c = ws["B1"]
    c.value = "📊  xtrae — Estado de Cuenta BCP"
    c.font = Font(bold=True, size=18, color=BLANCO, name="Calibri")
    c.fill = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("B3:J3")
    periodo = (f"Período: {df['Fecha'].iloc[0]}  →  {df['Fecha'].iloc[-1]}"
               f"     |     {len(df)} transacciones")
    c2 = ws["B3"]
    c2.value = periodo
    c2.font = Font(size=10, italic=True, color=GRIS_OSC, name="Calibri")
    c2.fill = PatternFill("solid", fgColor="E8F0FE")
    c2.alignment = Alignment(horizontal="center", vertical="center")

    # ── KPI CARDS (filas 5-7) ────────────────────────────────────────
    # 3 cards: Ingresos (B-D), Egresos (E-G), Balance (H-J)
    kpis = [
        ("💰  Total Ingresos",  total_credito,                  VERDE, 2, 4),
        ("💸  Total Egresos",   total_debito,                   ROJO,  5, 7),
        ("📈  Balance Neto",    total_credito - total_debito,
         AZUL if (total_credito - total_debito) >= 0 else ROJO, 8, 10),
    ]
    for titulo, valor, color, c_ini, c_fin in kpis:
        ini_letra = get_column_letter(c_ini)
        fin_letra = get_column_letter(c_fin)
        ws.merge_cells(f"{ini_letra}5:{fin_letra}5")
        ct = ws.cell(row=5, column=c_ini, value=titulo)
        ct.font = Font(bold=True, size=11, color=BLANCO, name="Calibri")
        ct.fill = PatternFill("solid", fgColor=color)
        ct.alignment = Alignment(horizontal="center", vertical="center")

        ws.merge_cells(f"{ini_letra}6:{fin_letra}6")
        cv = ws.cell(row=6, column=c_ini, value=valor)
        cv.font = Font(bold=True, size=16, color=color, name="Calibri")
        cv.fill = PatternFill("solid", fgColor=GRIS_CLAR)
        cv.alignment = Alignment(horizontal="center", vertical="center")
        cv.number_format = '"S/. "#,##0.00'

        ws.merge_cells(f"{ini_letra}7:{fin_letra}7")
        ws.cell(row=7, column=c_ini).fill = PatternFill("solid", fgColor=GRIS_CLAR)

    # ── HOJA DE DATOS AUXILIARES (oculta) ───────────────────────────
    wd = wb.create_sheet("_datos")

    # --- Tabla 1: Top egresos por categoría (excluye "Otro" si hay más categorías) ---
    # Filtrar categorías con débitos reales
    con_debito = resumen_df[resumen_df["Total_Débito"] < 0].copy()
    if len(con_debito) == 0:
        con_debito = resumen_df.copy()
    # Excluir "Otro" si hay al menos 2 categorías más
    sin_otro = con_debito[con_debito["Categoría"] != "Otro"]
    top_egr = sin_otro if len(sin_otro) >= 2 else con_debito
    top_egr = top_egr.sort_values("Total_Débito", ascending=True).head(8)  # más gasto primero

    wd.cell(row=1, column=1, value="Categoría")
    wd.cell(row=1, column=2, value="Egresos S/.")
    for i, (_, row) in enumerate(top_egr.iterrows(), start=2):
        wd.cell(row=i, column=1, value=row["Categoría"])
        wd.cell(row=i, column=2, value=abs(float(row["Total_Débito"])))
    n_egr = len(top_egr)

    # --- Tabla 2: Top ingresos por categoría ---
    con_credito = resumen_df[resumen_df["Total_Crédito"] > 0].copy()
    top_ing = con_credito.sort_values("Total_Crédito", ascending=False).head(8)
    wd.cell(row=1, column=4, value="Categoría")
    wd.cell(row=1, column=5, value="Ingresos S/.")
    for i, (_, row) in enumerate(top_ing.iterrows(), start=2):
        wd.cell(row=i, column=4, value=row["Categoría"])
        wd.cell(row=i, column=5, value=float(row["Total_Crédito"]))
    n_ing = len(top_ing)

    # --- Tabla 3: Saldo por día (línea) ---
    df_temp = df.copy()
    df_temp["Fecha_dt"] = pd.to_datetime(df_temp["Fecha"], format="%d/%m/%Y", errors="coerce")
    # Último saldo de cada día (mismo día puede tener muchas transacciones)
    saldo_dia = (
        df_temp[df_temp["Saldo"] > 0]
        .groupby("Fecha_dt")["Saldo"]
        .last().reset_index().sort_values("Fecha_dt")
    )
    wd.cell(row=1, column=7, value="Fecha")
    wd.cell(row=1, column=8, value="Saldo")
    for i, (_, row) in enumerate(saldo_dia.iterrows(), start=2):
        wd.cell(row=i, column=7, value=row["Fecha_dt"].strftime("%d/%m"))
        wd.cell(row=i, column=8, value=float(row["Saldo"]))
    n_dias = len(saldo_dia)

    wd.sheet_state = "hidden"

    # ── GRÁFICO 1: BARRAS HORIZONTALES — Top egresos por categoría ──
    bar = BarChart()
    bar.type = "bar"          # horizontal
    bar.grouping = "clustered"
    bar.title = "Top Egresos por Categoría (S/.)"
    bar.style = 26
    bar.y_axis.title = ""
    bar.x_axis.title = "S/."
    bar.width = 20
    bar.height = 14
    bar.y_axis.tickLblPos = "low"   # etiquetas de categoría a la izquierda

    deb_ref  = Reference(wd, min_col=2, min_row=1, max_row=1 + n_egr)
    cats_ref = Reference(wd, min_col=1, min_row=2, max_row=1 + n_egr)
    bar.add_data(deb_ref, titles_from_data=True)
    bar.set_categories(cats_ref)
    bar.series[0].graphicalProperties.solidFill = ROJO
    ws.add_chart(bar, "B9")

    # ── GRÁFICO 2: BARRAS HORIZONTALES — Top ingresos por categoría ──
    bar2 = BarChart()
    bar2.type = "bar"
    bar2.grouping = "clustered"
    bar2.title = "Top Ingresos por Categoría (S/.)"
    bar2.style = 26
    bar2.x_axis.title = "S/."
    bar2.width = 20
    bar2.height = 14
    bar2.y_axis.tickLblPos = "low"

    ing_ref  = Reference(wd, min_col=5, min_row=1, max_row=1 + n_ing)
    cats2_ref = Reference(wd, min_col=4, min_row=2, max_row=1 + n_ing)
    bar2.add_data(ing_ref, titles_from_data=True)
    bar2.set_categories(cats2_ref)
    bar2.series[0].graphicalProperties.solidFill = VERDE
    ws.add_chart(bar2, "F9")

    # ── GRÁFICO 3: LÍNEA — Evolución del saldo ───────────────────────
    line = LineChart()
    line.title = "Evolución del Saldo"
    line.style = 10
    line.y_axis.title = "S/."
    line.x_axis.title = "Fecha"
    line.width = 38
    line.height = 14

    saldo_ref  = Reference(wd, min_col=8, min_row=1, max_row=1 + n_dias)
    fechas_ref = Reference(wd, min_col=7, min_row=2, max_row=1 + n_dias)
    line.add_data(saldo_ref, titles_from_data=True)
    line.set_categories(fechas_ref)
    line.series[0].graphicalProperties.line.solidFill = AZUL
    line.series[0].graphicalProperties.line.width = 20000
    ws.add_chart(line, "B30")


# ─────────────────────────────────────────────
# FUNCIÓN PRINCIPAL
# ─────────────────────────────────────────────

def parsear_bcp(pdf_path: str, password: str = "", output_path: str = None) -> dict:
    """
    Parsea un estado de cuenta BCP y genera Excel categorizado.

    Args:
        pdf_path: Ruta al PDF del BCP
        password: Contraseña del PDF (RUC o DNI del titular)
        output_path: Ruta de salida del Excel (opcional)

    Returns:
        dict con: movimientos, excel_path, resumen, errores, es_bcp
    """
    resultado = {
        "movimientos": [],
        "excel_path": None,
        "resumen": {},
        "errores": [],
        "es_bcp": False,
        "cuenta": "",
        "periodo": "",
    }

    # 1. Preprocesar — quitar $BOP$ si existe
    pdf_bytes = quitar_prefijo_bop(pdf_path)
    pdf_stream = io.BytesIO(pdf_bytes)

    # 2. Abrir PDF
    try:
        pdf = pdfplumber.open(pdf_stream, password=password)
    except Exception as e:
        resultado["errores"].append(f"No se pudo abrir el PDF: {e}")
        return resultado

    # 3. Verificar que es BCP
    try:
        primera = pdf.pages[0].extract_text() or ""
        if not any(x in primera.upper() for x in ["BCP", "BANCO DE CREDITO", "ESTADO DE CUENTA"]):
            resultado["errores"].append("El PDF no parece ser un estado de cuenta del BCP.")
            pdf.close()
            return resultado
        resultado["es_bcp"] = True
    except Exception as e:
        resultado["errores"].append(f"Error leyendo primera página: {e}")
        pdf.close()
        return resultado

    # 4. Detectar año del período
    año = detectar_periodo(primera)

    # 5. Extraer cuenta y titular
    match_cuenta = re.search(r"(\d{3}-\d{7}-\d-\d{2})", primera)
    if match_cuenta:
        resultado["cuenta"] = match_cuenta.group(1)

    # 6. Parsear todas las páginas
    movimientos = []
    for num_pag, pagina in enumerate(pdf.pages, start=1):
        texto = pagina.extract_text() or ""
        movs_pag = parsear_pagina(texto, año)
        movimientos.extend(movs_pag)

    pdf.close()

    if not movimientos:
        resultado["errores"].append(
            "No se encontraron movimientos. "
            "El PDF podría tener un formato diferente al esperado."
        )
        return resultado

    resultado["movimientos"] = movimientos

    # 7. Crear DataFrame — preservar orden original del PDF (NO ordenar por fecha,
    #    ya que el BCP puede tener varias transacciones el mismo día en orden correcto)
    df = pd.DataFrame(movimientos)
    df["Fecha"] = pd.to_datetime(df["Fecha"], format="%d/%m/%Y", errors="coerce")
    df["Fecha"] = df["Fecha"].dt.strftime("%d/%m/%Y")  # volver a string, sin reordenar

    # 8. Resumen por categoría
    resumen_df = df.groupby("Categoría").agg(
        Total_Débito=("Débito", "sum"),
        Total_Crédito=("Crédito", "sum"),
        Transacciones=("Descripción", "count")
    ).reset_index()
    # Total_Débito es negativo → ordenar de menor (más gasto) a mayor para rank
    resumen_df = resumen_df.sort_values("Total_Débito", ascending=True)

    resultado["resumen"] = resumen_df.to_dict("records")

    # 9. Totales globales (débito es negativo → abs para mostrar)
    total_debito  = df["Débito"].abs().sum()   # monto gastado (positivo para KPIs)
    total_credito = df["Crédito"].sum()
    print(f"\n✅ {len(movimientos)} movimientos extraídos")
    print(f"   Total débitos:  S/. {total_debito:>12,.2f}")
    print(f"   Total créditos: S/. {total_credito:>12,.2f}")

    # 10. Generar Excel
    if output_path is None:
        nombre = Path(pdf_path).stem
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_path = str(Path(pdf_path).parent / f"{nombre}_xtrae_{ts}.xlsx")

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Transacciones", index=False)
        resumen_df.to_excel(writer, sheet_name="Resumen", index=False)

        # ── DASHBOARD ──────────────────────────────────────────────
        wb = writer.book
        _agregar_dashboard(wb, df, resumen_df, total_debito, total_credito)

    resultado["excel_path"] = output_path
    print(f"📊 Excel guardado: {output_path}")

    if resultado["errores"]:
        print(f"⚠️  Advertencias: {resultado['errores']}")

    return resultado


# ─────────────────────────────────────────────
# EJECUCIÓN DIRECTA
# ─────────────────────────────────────────────

if __name__ == "__main__":
    import sys
    import getpass

    if len(sys.argv) < 2:
        print("Uso: python bcp_parser.py ruta/al/estado_cuenta.pdf [contraseña]")
        sys.exit(1)

    pdf_path = sys.argv[1]
    if len(sys.argv) >= 3:
        password = sys.argv[2]
    else:
        password = getpass.getpass("Contraseña del PDF (DNI/RUC): ")

    print(f"📄 Procesando: {pdf_path}")
    resultado = parsear_bcp(pdf_path, password=password)

    if resultado["errores"] and not resultado["movimientos"]:
        print(f"❌ Error: {resultado['errores']}")
        sys.exit(1)

    print(f"\n📋 RESUMEN POR CATEGORÍA:")
    for item in resultado["resumen"]:
        print(f"  {item['Categoría']:25} | "
              f"Débito: S/.{abs(item['Total_Débito']):>10,.2f} | "
              f"Crédito: S/.{item['Total_Crédito']:>10,.2f} | "
              f"Txn: {item['Transacciones']}")
