"""Crea los archivos de entrada de la muestra. TODOS LOS DATOS SON INVENTADOS.

Simula lo que suele entregar una empresa: archivos separados y con errores
(duplicados, fechas en dos formatos, decimales con coma, celdas vacías).

Uso:  py -3.12 1_crear_datos_ficticios.py
"""
from pathlib import Path

import numpy as np
import pandas as pd

ENTRADA = Path(__file__).parent / "datos_entrada"
PLANTAS = {"Norte": 1.15, "Centro": 1.0, "Sur": 0.85}
LINEAS = {"Envases": (4200, 2650), "Tapas": (950, 560), "Etiquetas": (380, 215)}  # precio, costo
MESES = pd.period_range("2026-01", "2026-11", freq="M")


def crear_ventas(rng):
    filas, numero = [], 1
    for i, mes in enumerate(MESES):
        for planta, peso in PLANTAS.items():
            caida = 0.86 if planta == "Sur" and i >= 9 else 1.0
            for linea, (precio, costo) in LINEAS.items():
                for _ in range(14):
                    filas.append({
                        "fecha": mes.start_time + pd.Timedelta(days=int(rng.integers(0, mes.days_in_month))),
                        "factura": f"F-{numero:05d}",
                        "planta": planta,
                        "linea": linea,
                        "unidades": int(rng.normal(620, 110) * peso * caida * (1 + 0.012 * i)),
                        "precio_unitario": round(precio * rng.normal(1, 0.03), 2),
                        "costo_unitario": round(costo * (1 + 0.006 * i) * rng.normal(1, 0.02), 2),
                    })
                    numero += 1
    return pd.DataFrame(filas).sort_values(["fecha", "factura"], ignore_index=True)


def crear_operacion(rng):
    filas = []
    for dia in pd.date_range("2026-01-01", "2026-11-30"):
        if dia.dayofweek == 6:
            continue
        for planta, peso in PLANTAS.items():
            problema = planta == "Sur" and dia.month >= 10
            paro = float(np.clip(rng.gamma(2.0, 0.42) + (1.3 if problema else 0), 0, 9))
            producidas = int(1500 * peso * (16 - paro) / 16 * rng.normal(1, 0.05))
            tasa = np.clip(rng.normal(0.031 if problema else 0.018, 0.005), 0.002, 0.08)
            filas.append({"fecha": dia, "planta": planta, "horas_programadas": 16,
                          "horas_paro": round(paro, 2), "unidades_producidas": producidas,
                          "unidades_defectuosas": int(producidas * tasa)})
    return pd.DataFrame(filas)


def ensuciar_ventas(df, rng):
    """Convierte a texto e introduce errores típicos de captura."""
    t = df.copy()
    t["fecha"] = df["fecha"].dt.strftime("%Y-%m-%d")
    otras = rng.choice(len(t), 160, replace=False)
    t.loc[otras, "fecha"] = df.loc[otras, "fecha"].dt.strftime("%d/%m/%Y")
    t["precio_unitario"] = df["precio_unitario"].map("{:.2f}".format)
    coma = rng.choice(len(t), 120, replace=False)
    t.loc[coma, "precio_unitario"] = df.loc[coma, "precio_unitario"].map(
        lambda v: f"{v:,.2f}".replace(",", "_").replace(".", ",").replace("_", "."))
    nombres = rng.choice(len(t), 90, replace=False)
    t.loc[nombres[:45], "planta"] = t.loc[nombres[:45], "planta"].str.upper()
    t.loc[nombres[45:], "planta"] = " " + t.loc[nombres[45:], "planta"].str.lower() + " "
    malas = rng.choice(len(t), 14, replace=False)
    t["unidades"] = t["unidades"].astype(str)
    t.loc[malas[:8], "precio_unitario"] = ""
    t.loc[malas[8:], "unidades"] = "-" + t.loc[malas[8:], "unidades"]
    repetidas = t.loc[rng.choice(len(t), 23, replace=False)]
    return pd.concat([t, repetidas], ignore_index=True)


def main():
    rng = np.random.default_rng(2026)
    ENTRADA.mkdir(exist_ok=True)
    ventas = crear_ventas(rng)
    operacion = crear_operacion(rng)

    bruto = ventas.assign(v=ventas["unidades"] * ventas["precio_unitario"])
    por_mes = bruto.groupby(bruto["fecha"].dt.to_period("M"))["v"].sum()
    metas = pd.DataFrame({"mes": [str(m) for m in MESES],
                          "meta_ventas": [round(por_mes.mean() * (0.95 + 0.012 * i), -5) for i in range(len(MESES))]})
    gastos = pd.DataFrame([
        {"mes": str(m), "categoria": c, "valor": round(base * rng.normal(1, 0.05) * (1 + 0.004 * i), -3)}
        for i, m in enumerate(MESES)
        for c, base in {"Nómina": 23_000_000, "Energía": 8_500_000, "Mantenimiento": 6_000_000, "Logística": 7_200_000}.items()])

    ensuciar_ventas(ventas, rng).to_csv(ENTRADA / "ventas.csv", index=False, encoding="utf-8-sig")
    sucia = operacion.assign(fecha=operacion["fecha"].dt.strftime("%Y-%m-%d"))
    sucia.loc[rng.choice(len(sucia), 5, replace=False), "horas_paro"] = 99  # imposible: el día tiene 16 h
    sucia.to_csv(ENTRADA / "operacion.csv", index=False, encoding="utf-8-sig")
    gastos.to_csv(ENTRADA / "gastos.csv", index=False, encoding="utf-8-sig")
    metas.to_excel(ENTRADA / "metas.xlsx", index=False)
    print(f"Datos ficticios creados en: {ENTRADA}")


if __name__ == "__main__":
    main()
