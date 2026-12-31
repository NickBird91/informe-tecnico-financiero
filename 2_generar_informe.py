"""Convierte los archivos de entrada en un informe técnico y financiero.

Lee ventas, operación, gastos y metas; corrige lo que tiene una única lectura
posible; aparta lo dudoso con su motivo; y crea un Excel con fórmulas vivas y
un PDF de una página.

Uso:  py -3.12 2_generar_informe.py                 (último mes disponible)
      py -3.12 2_generar_informe.py --mes 2026-08   (un mes concreto)
"""
import argparse
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

CARPETA = Path(__file__).parent
ENTRADA, SALIDA = CARPETA / "datos_entrada", CARPETA / "informes"

# Límites que disparan las alertas: se cambian aquí o en la hoja Resumen.
META_CUMPLIMIENTO, MAX_PARO, MAX_DEFECTOS = 0.95, 0.08, 0.025
MES_ES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
AZUL, TINTA, GRIS, ROJO = "#257de0", "#191919", "#666666", "#dc3c3d"


# ---------- Limpieza ----------
def a_numero(texto):
    """Acepta 1234.50 y también 1.234,50."""
    t = texto.str.strip()
    con_coma = t.str.contains(",", na=False)
    t = t.where(~con_coma, t.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    return pd.to_numeric(t, errors="coerce")


def a_fecha(texto):
    """Acepta AAAA-MM-DD y DD/MM/AAAA, sin adivinar otros formatos."""
    iso = pd.to_datetime(texto, format="%Y-%m-%d", errors="coerce")
    return iso.fillna(pd.to_datetime(texto, format="%d/%m/%Y", errors="coerce"))


def leer(nombre):
    crudo = pd.read_csv(ENTRADA / nombre, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    crudo.insert(0, "fila_origen", range(2, len(crudo) + 2))
    return crudo


def separar(df, reglas, archivo):
    """Aparta las filas que incumplen una regla; cada una queda con un solo motivo."""
    motivo = pd.Series("", index=df.index)
    for texto, falla in reglas:
        motivo = motivo.mask((motivo == "") & falla, texto)
    malas = df[motivo != ""]
    incidencias = pd.DataFrame({"archivo": archivo, "fila_origen": malas["fila_origen"],
                                "referencia": malas.get("factura", malas["planta"]),
                                "motivo": motivo[motivo != ""]})
    return df[motivo == ""].drop(columns="fila_origen").reset_index(drop=True), incidencias


def limpiar_ventas():
    crudo = leer("ventas.csv")
    v = crudo.copy()
    v["fecha"] = a_fecha(crudo["fecha"])
    v["planta"] = crudo["planta"].str.strip().str.capitalize()
    for c in ("unidades", "precio_unitario", "costo_unitario"):
        v[c] = a_numero(crudo[c])
    corregidas = {
        "Fechas en DD/MM/AAAA convertidas": int(crudo["fecha"].str.contains("/").sum()),
        "Precios con coma decimal convertidos": int(crudo["precio_unitario"].str.contains(",").sum()),
        "Nombres de planta unificados": int((crudo["planta"] != v["planta"]).sum()),
    }
    limpias, incidencias = separar(v, [
        ("Fila duplicada", v.duplicated(subset=[c for c in v if c != "fila_origen"])),
        ("Fecha no válida", v["fecha"].isna()),
        ("Precio o costo vacío", v["precio_unitario"].isna() | v["costo_unitario"].isna()),
        ("Unidades vacías, cero o negativas", ~(v["unidades"] > 0)),
    ], "ventas.csv")
    return limpias, incidencias, corregidas, len(crudo)


def limpiar_operacion():
    crudo = leer("operacion.csv")
    o = crudo.copy()
    o["fecha"] = a_fecha(crudo["fecha"])
    for c in ("horas_programadas", "horas_paro", "unidades_producidas", "unidades_defectuosas"):
        o[c] = a_numero(crudo[c])
    limpias, incidencias = separar(o, [
        ("Fila duplicada", o.duplicated(subset=["fecha", "planta"])),
        ("Horas de paro mayores que las programadas", ~(o["horas_paro"] <= o["horas_programadas"])),
    ], "operacion.csv")
    return limpias, incidencias, len(crudo)


# ---------- Cálculo ----------
def calcular(ventas, operacion, gastos, metas):
    v = ventas.assign(mes=ventas["fecha"].dt.strftime("%Y-%m"),
                      venta=ventas["unidades"] * ventas["precio_unitario"],
                      costo=ventas["unidades"] * ventas["costo_unitario"])
    o = operacion.assign(mes=operacion["fecha"].dt.strftime("%Y-%m"))
    m = metas.set_index("mes")[["meta_ventas"]]
    m[["venta", "costo"]] = v.groupby("mes")[["venta", "costo"]].sum()
    m["gastos"] = gastos.groupby("mes")["valor"].sum()
    m["margen"] = (m["venta"] - m["costo"] - m["gastos"]) / m["venta"]
    m["cumplimiento"] = m["venta"] / m["meta_ventas"]
    campos = ["horas_programadas", "horas_paro", "unidades_producidas", "unidades_defectuosas"]
    p = o.groupby(["mes", "planta"])[campos].sum()
    t = o.groupby("mes")[campos].sum()
    for d in (p, t):
        d["paro"] = d["horas_paro"] / d["horas_programadas"]
        d["defectos"] = d["unidades_defectuosas"] / d["unidades_producidas"]
    return m.join(t[["paro", "defectos"]]), p


def pct(x):
    return f"{x * 100:.1f} %".replace(".", ",")


def millones(x):
    return f"${x / 1e6:,.1f} M".replace(",", "_").replace(".", ",").replace("_", ".")


def nombre_mes(mes):
    return f"{MES_ES[int(mes[5:]) - 1]} {mes[:4]}"


def lectura_rapida(m, p, mes):
    """Frases escritas a partir de las cifras. Devuelve (es_alerta, texto)."""
    a, frases = m.loc[mes], []
    frases.append((a["cumplimiento"] < META_CUMPLIMIENTO,
                   f"Las ventas fueron {millones(a['venta'])}, el {pct(a['cumplimiento'])} de la meta."))
    anteriores = m.index[m.index < mes]
    if len(anteriores):
        cambio = (a["margen"] - m.loc[anteriores[-1], "margen"]) * 100
        verbo = "subió" if cambio >= 0 else "bajó"
        frases.append((cambio <= -1, f"El margen operacional {verbo} {abs(cambio):.1f} puntos".replace(".", ",")
                       + f" frente al mes anterior y quedó en {pct(a['margen'])}."))
    for campo, limite, texto in (("paro", MAX_PARO, "del tiempo programado en paro"),
                                 ("defectos", MAX_DEFECTOS, "de unidades defectuosas")):
        fuera = p.loc[mes][p.loc[mes][campo] > limite][campo].sort_values(ascending=False)
        detalle = "; ".join(f"{k}: {pct(x)}" for k, x in fuera.items())
        frases.append((len(fuera) > 0, f"Sobre el límite de {pct(limite)} {texto}: {detalle}." if len(fuera)
                       else f"Ninguna planta supera el límite de {pct(limite)} {texto}."))
    return frases


# ---------- Excel ----------
def escribir_tabla(ws, df, formatos=None):
    ws.append(list(df.columns))
    for fila in df.itertuples(index=False):
        ws.append([x.to_pydatetime() if isinstance(x, pd.Timestamp) else x for x in fila])
    vestir(ws, 1, len(df.columns))
    for col, f in (formatos or {}).items():
        for celda in ws[get_column_letter(list(df.columns).index(col) + 1)][1:]:
            celda.number_format = f
    ws.auto_filter.ref = ws.dimensions


def vestir(ws, fila, columnas, ancho=18, congelar=True):
    for c in range(1, columnas + 1):
        x = ws.cell(fila, c)
        x.font, x.fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="0E3D7E")
        x.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = ancho
    if congelar:
        ws.freeze_panes = ws.cell(fila + 1, 1)


def crear_excel(ruta, ventas, operacion, gastos, metas, incidencias, control, mes):
    wb = Workbook()
    wb.properties.creator = "Nicolás Pájaro Galvis"
    r = wb.active
    r.title = "Resumen"
    hm, hp, hc, hi = (wb.create_sheet(n) for n in ("Mensual", "Plantas", "Calidad de datos", "Incidencias"))
    dv, do, dg = (wb.create_sheet(n) for n in ("Datos ventas", "Datos operación", "Datos gastos"))

    v = ventas.copy()
    v.insert(0, "mes", v["fecha"].dt.strftime("%Y-%m"))
    escribir_tabla(dv, v.assign(venta=None, costo=None), {"fecha": "yyyy-mm-dd", "precio_unitario": "#,##0.00",
                                                          "costo_unitario": "#,##0.00", "venta": "#,##0", "costo": "#,##0"})
    for f in range(2, len(v) + 2):  # A mes, B fecha, C factura, D planta, E línea, F unidades, G precio, H costo
        dv[f"I{f}"], dv[f"J{f}"] = f"=F{f}*G{f}", f"=F{f}*H{f}"
    o = operacion.copy()
    o.insert(0, "mes", o["fecha"].dt.strftime("%Y-%m"))
    escribir_tabla(do, o, {"fecha": "yyyy-mm-dd"})
    escribir_tabla(dg, gastos, {"valor": "#,##0"})

    def rango(hoja, col, n):
        return f"'{hoja}'!${col}$2:${col}${n + 1}"
    V, O, G = (lambda c: rango("Datos ventas", c, len(v))), (lambda c: rango("Datos operación", c, len(o))), \
              (lambda c: rango("Datos gastos", c, len(gastos)))

    hm.append(["Mes", "Meta de ventas", "Ventas", "Cumplimiento", "Costo de ventas", "Gastos",
               "Resultado operacional", "Margen operacional", "% tiempo en paro", "% defectos"])
    for f, x in enumerate(metas.itertuples(index=False), 2):
        hm.append([x.mes, x.meta_ventas, f"=SUMIFS({V('I')},{V('A')},A{f})", f"=C{f}/B{f}",
                   f"=SUMIFS({V('J')},{V('A')},A{f})", f"=SUMIFS({G('C')},{G('A')},A{f})", f"=C{f}-E{f}-F{f}", f"=G{f}/C{f}",
                   f"=SUMIFS({O('E')},{O('A')},A{f})/SUMIFS({O('D')},{O('A')},A{f})",
                   f"=SUMIFS({O('G')},{O('A')},A{f})/SUMIFS({O('F')},{O('A')},A{f})"])
        for c in "BCEFG":
            hm[f"{c}{f}"].number_format = "$#,##0"
        for c in "DHIJ":
            hm[f"{c}{f}"].number_format = "0.0%"
    vestir(hm, 1, 10)
    ult = len(metas) + 1

    hp.append(["Planta", "Mes elegido", "Ventas", "Horas programadas", "Horas de paro", "% tiempo en paro",
               "Unidades producidas", "Unidades defectuosas", "% defectos"])
    plantas = sorted(o["planta"].unique())
    for f, planta in enumerate(plantas, 2):
        suma = lambda c: f"=SUMIFS({O(c)},{O('A')},B{f},{O('C')},A{f})"
        hp.append([planta, "=Resumen!$B$4", f"=SUMIFS({V('I')},{V('A')},B{f},{V('D')},A{f})", suma("D"), suma("E"),
                   f"=E{f}/D{f}", suma("F"), suma("G"), f"=H{f}/G{f}"])
        for c, nf in zip("CDEFGHI", ["$#,##0", "#,##0", "#,##0.0", "0.0%", "#,##0", "#,##0", "0.0%"]):
            hp[f"{c}{f}"].number_format = nf
    vestir(hp, 1, 9)

    # Resumen: al cambiar el mes en B4 se recalcula todo.
    r["A1"], r["A1"].font = "Informe técnico y financiero", Font(size=18, bold=True)
    r["A2"], r["A2"].font = "Muestra de portafolio. Empresa y datos ficticios.", Font(italic=True, color="666666")
    r["A4"], r["B4"] = "Mes (elige en la lista)", mes
    r["B4"].fill, r["B4"].font = PatternFill("solid", fgColor="FFF2CC"), Font(bold=True)
    lista = DataValidation(type="list", formula1=f"Mensual!$A$2:$A${ult}", allow_blank=False)
    r.add_data_validation(lista)
    lista.add("B4")
    for c, t in enumerate(["Indicador", "Resultado", "Límite", "Estado"], 1):
        r.cell(6, c, t)
    vestir(r, 6, 4, congelar=False)
    busca = lambda col: f"=INDEX(Mensual!${col}$2:${col}${ult},MATCH($B$4,Mensual!$A$2:$A${ult},0))"
    filas = [("Ventas", "C", "$#,##0", None, None), ("Cumplimiento de la meta", "D", "0.0%", META_CUMPLIMIENTO, "<"),
             ("Resultado operacional", "G", "$#,##0", None, None), ("Margen operacional", "H", "0.0%", None, None),
             ("Tiempo en paro (todas las plantas)", "I", "0.0%", MAX_PARO, ">"),
             ("Unidades defectuosas (todas las plantas)", "J", "0.0%", MAX_DEFECTOS, ">")]
    for f, (nombre, col, nf, limite, signo) in enumerate(filas, 7):
        r[f"A{f}"], r[f"B{f}"] = nombre, busca(col)
        r[f"B{f}"].number_format = nf
        if limite is not None:
            r[f"C{f}"], r[f"D{f}"] = limite, f'=IF(B{f}{signo}C{f},"Revisar","En rango")'
            r[f"C{f}"].number_format, r[f"C{f}"].fill = nf, PatternFill("solid", fgColor="FFF2CC")
    r.append([])
    for c, t in enumerate(["Planta", "% tiempo en paro", "% defectos", "Estado"], 1):
        r.cell(14, c, t)
    vestir(r, 14, 4, congelar=False)
    for i in range(len(plantas)):
        f = 15 + i
        r[f"A{f}"], r[f"B{f}"], r[f"C{f}"] = f"=Plantas!A{i + 2}", f"=Plantas!F{i + 2}", f"=Plantas!I{i + 2}"
        r[f"D{f}"] = f'=IF(OR(B{f}>$C$11,C{f}>$C$12),"Revisar","En rango")'
        r[f"B{f}"].number_format = r[f"C{f}"].number_format = "0.0%"
    r.conditional_formatting.add("D7:D17", FormulaRule(formula=['$D7="Revisar"'], font=Font(color="C00000", bold=True)))
    r["A19"] = "Las celdas amarillas se pueden cambiar. El resto son fórmulas."
    r["A19"].font = Font(italic=True, color="666666")
    r.column_dimensions["A"].width = 40
    r.sheet_view.showGridLines = False

    barras = BarChart()
    barras.title, barras.height, barras.width = "Ventas y meta por mes", 7.5, 17
    barras.add_data(Reference(hm, min_col=2, max_col=3, min_row=1, max_row=ult), titles_from_data=True)
    barras.set_categories(Reference(hm, min_col=1, min_row=2, max_row=ult))
    for s, color in zip(barras.series, ("BFBFBF", "257DE0")):
        s.graphicalProperties.solidFill = color
    linea = LineChart()
    linea.title, linea.height, linea.width, linea.legend = "Margen operacional por mes", 7.5, 17, None
    linea.add_data(Reference(hm, min_col=8, min_row=1, max_row=ult), titles_from_data=True)
    linea.set_categories(Reference(hm, min_col=1, min_row=2, max_row=ult))
    linea.series[0].graphicalProperties.line.solidFill, linea.series[0].smooth = "257DE0", False
    barras.y_axis.number_format, linea.y_axis.number_format = '$#,##0,,"M"', "0%"
    for g in (barras, linea):
        g.x_axis.delete = g.y_axis.delete = False
        g.title.overlay = False
        g.y_axis.scaling.min = 0
        g.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E5E5E5"))
    barras.legend.position, barras.legend.overlay = "b", False
    r.add_chart(barras, "F2")
    r.add_chart(linea, "F18")

    hc.append(["Control", "Cantidad"])
    for x in control:
        hc.append(x)
    vestir(hc, 1, 2)
    hc.column_dimensions["A"].width = 58
    escribir_tabla(hi, incidencias)
    hi.column_dimensions["D"].width = 46
    for ws in wb:
        ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(ruta)


# ---------- PDF ----------
def crear_pdf(ruta, m, p, mes, control_corto):
    plt.rcParams.update({"font.family": "DejaVu Sans", "font.size": 8, "text.color": TINTA,
                         "axes.edgecolor": "#cccccc", "xtick.color": GRIS, "ytick.color": GRIS})
    fig = plt.figure(figsize=(8.27, 11.69))
    fig.text(.07, .952, "Informe técnico y financiero", fontsize=19, weight="bold")
    fig.text(.07, .932, f"{nombre_mes(mes).capitalize()}  ·  Muestra de portafolio: empresa y datos ficticios", fontsize=9, color=GRIS)
    a = m.loc[mes]
    for i, (t, x) in enumerate((("Ventas", millones(a["venta"])), ("Cumplimiento de meta", pct(a["cumplimiento"])),
                                ("Margen operacional", pct(a["margen"])), ("Tiempo en paro", pct(a["paro"])))):
        fig.text(.07 + i * .222, .893, t, fontsize=8.5, color=GRIS)
        fig.text(.07 + i * .222, .866, x, fontsize=17, weight="bold")
    fig.text(.07, .826, "Lectura rápida", fontsize=11.5, weight="bold")
    for i, (alerta, texto) in enumerate(lectura_rapida(m, p, mes)):
        y = .803 - i * .021
        fig.text(.07, y, "▲ Revisar" if alerta else "● En rango", fontsize=8.5, weight="bold", color=ROJO if alerta else GRIS)
        fig.text(.18, y, texto, fontsize=9)

    hist = m.loc[:mes]
    x, etiquetas = range(len(hist)), [MES_ES[int(k[5:]) - 1] for k in hist.index]

    def ejes(caja, titulo):
        ax = fig.add_axes(caja)
        ax.set_title(titulo, loc="left", fontsize=10.5, weight="bold", pad=10)
        ax.spines[["top", "right", "left"]].set_visible(False)
        ax.tick_params(length=0)
        return ax

    ax = ejes([.11, .49, .82, .185], "Ventas por mes frente a la meta (millones)")
    ax.bar(x, hist["venta"] / 1e6, width=.55, color=AZUL, label="Ventas")
    ax.scatter(x, hist["meta_ventas"] / 1e6, marker="_", s=620, linewidths=2, color=TINTA, label="Meta", zorder=3)
    ax.set_xticks(list(x), etiquetas)
    ax.set_ylim(0, max(hist["venta"].max(), hist["meta_ventas"].max()) / 1e6 * 1.12)
    ax.grid(axis="y", color="#ececec")
    ax.set_axisbelow(True)
    ax.legend(frameon=False, ncol=2, loc="lower right", bbox_to_anchor=(1, 1), markerscale=.35)

    ax = ejes([.11, .285, .82, .125], "Margen operacional por mes")
    ax.plot(x, hist["margen"] * 100, color=AZUL, lw=2, marker="o", ms=5)
    ax.annotate(pct(hist["margen"].iloc[-1]), (len(hist) - 1, hist["margen"].iloc[-1] * 100),
                xytext=(0, 8), textcoords="offset points", ha="center", weight="bold")
    ax.set_xticks(list(x), etiquetas)
    lo, hi = hist["margen"].min() * 100, hist["margen"].max() * 100
    ax.set_ylim(lo - 2, hi + 2.5)
    ax.yaxis.set_major_formatter(lambda v, _: f"{v:.0f} %")
    ax.grid(axis="y", color="#ececec")

    for caja, campo, limite, titulo in (([.14, .095, .32, .11], "paro", MAX_PARO, "Tiempo en paro por planta"),
                                        ([.61, .095, .32, .11], "defectos", MAX_DEFECTOS, "Defectos por planta")):
        ax, d = ejes(caja, titulo), p.loc[mes][campo].sort_values() * 100
        ax.barh(d.index, d, height=.5, color=AZUL)
        for i, val in enumerate(d):
            ax.text(max(d.max(), limite * 100) * .02, i, pct(val / 100), va="center", weight="bold", color="white")
        ax.axvline(limite * 100, color=TINTA, lw=1.2, ls="--")
        ax.set_xlim(0, max(d.max(), limite * 100) * 1.3)
        ax.set_xticks([])
        ax.spines["bottom"].set_visible(False)
        ax.set_xlabel(f"Línea punteada: límite de {pct(limite)}", color=GRIS, loc="left")
    fig.text(.07, .035, control_corto, fontsize=7.5, color=GRIS)
    fig.savefig(ruta)
    fig.savefig(ruta.with_suffix(".png"), dpi=150)
    plt.close(fig)


def main():
    args = argparse.ArgumentParser(description="Genera el informe mensual en Excel y PDF.")
    args.add_argument("--mes", help="Mes en formato AAAA-MM. Por defecto, el último disponible.")
    pedido = args.parse_args().mes

    ventas, inc_v, corregidas, leidas_v = limpiar_ventas()
    operacion, inc_o, leidas_o = limpiar_operacion()
    gastos = pd.read_csv(ENTRADA / "gastos.csv", encoding="utf-8-sig")
    metas = pd.read_excel(ENTRADA / "metas.xlsx", dtype={"mes": str})
    m, p = calcular(ventas, operacion, gastos, metas)
    mes = pedido or m.index.max()
    if mes not in m.index:
        raise SystemExit(f"No hay datos de {mes}. Meses disponibles: {', '.join(m.index)}")

    incidencias = pd.concat([inc_v, inc_o], ignore_index=True)
    assert leidas_v == len(ventas) + len(inc_v) and leidas_o == len(operacion) + len(inc_o), "Hay filas sin explicar"
    control = [("Filas leídas en ventas.csv", leidas_v), ("Filas usadas de ventas.csv", len(ventas)),
               ("Filas leídas en operacion.csv", leidas_o), ("Filas usadas de operacion.csv", len(operacion)),
               *[(f"Corregido: {k}", n) for k, n in corregidas.items()],
               *[(f"Apartado: {k}", int(n)) for k, n in incidencias["motivo"].value_counts().items()]]
    SALIDA.mkdir(exist_ok=True)
    ruta = SALIDA / f"Informe_{mes}"
    crear_excel(ruta.with_suffix(".xlsx"), ventas, operacion, gastos, metas, incidencias, control, mes)
    leidas = leidas_v + leidas_o
    crear_pdf(ruta.with_suffix(".pdf"), m, p, mes,
              f"Calidad de datos (todo el periodo): {leidas:,} filas leídas y {len(incidencias)} apartadas, "
              "cada una con su motivo en la hoja Incidencias del Excel.".replace(",", ".", 1))
    print(f"Listo: {ruta}.xlsx y .pdf")
    for alerta, texto in lectura_rapida(m, p, mes):
        print(" [REVISAR]" if alerta else " [ok]     ", texto)
    for k, n in control:
        print(f"   {k}: {n}")


if __name__ == "__main__":
    main()
