# Informe técnico y financiero automatizado

Un programa en Python que lee archivos con errores, los valida y genera un informe mensual en Excel y PDF.

**La empresa y todos los datos son ficticios.** El proyecto se desarrolló con asistencia de IA.

![Informe de noviembre de 2026](informes/Informe_2026-11.png)

## Qué hace

1. Lee ventas, operación, gastos y metas.
2. Unifica fechas, números y nombres escritos de distintas formas.
3. Aparta duplicados, precios vacíos, unidades negativas y horas de paro imposibles. Cada fila queda registrada con su motivo.
4. Calcula cumplimiento de la meta, margen operacional, tiempo en paro y defectos.
5. Compara los resultados con límites configurables y escribe las alertas del mes.
6. Genera un Excel con fórmulas y un PDF de una página.

## Cómo ejecutarlo

Requiere Python 3.12.

```
pip install -r requirements.txt
python 1_crear_datos_ficticios.py
python 2_generar_informe.py
python 2_generar_informe.py --mes 2026-10
```

El primer programa vuelve a crear los datos de ejemplo. El segundo genera el informe del último mes, o del mes que se indique.

## Archivos

| Ruta | Contenido |
|---|---|
| `1_crear_datos_ficticios.py` | Crea los datos de ejemplo, con errores incluidos |
| `2_generar_informe.py` | Limpia, calcula y genera el informe |
| `datos_entrada/` | Archivos de entrada ficticios |
| `informes/` | Informe de noviembre de 2026 |

## Límites conocidos

- Las filas apartadas no se suman, así que los totales pueden quedar por debajo del valor real hasta corregirlas.
- No detecta facturas repetidas con valores distintos ni nombres de planta mal escritos.
- Las fechas con barra se leen siempre como día/mes/año.
