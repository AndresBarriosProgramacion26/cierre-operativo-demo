# Cierre operativo: consolidación y trazabilidad

Caso de portafolio en Python y Excel, con datos completamente ficticios. El objetivo es consolidar dos exportaciones sin descartar filas silenciosamente.

## Qué contiene esta demo

[ejemplo-cierre.xlsx](ejemplo-cierre.xlsx) incluye las hojas de origen, los movimientos aceptados, un resumen y la trazabilidad por archivo y número de fila. No requiere macros. Esta muestra documenta el resultado; no distribuye la herramienta interna que lo generó.

| Control | Resultado |
| --- | ---: |
| Filas de origen | 10 |
| Movimientos incluidos | 7 |
| Copias exactas excluidas | 1 |
| Filas para revisión | 2 |
| Ingresos incluidos | 618.000 COP |
| Egresos incluidos | 259.000 COP |
| Saldo de movimientos | 359.000 COP |

## Cómo revisarlo

1. Abre **Origen ventas** y **Origen gastos** y cuenta sus filas, sin contar los encabezados.
2. Comprueba en **Trazabilidad** que la copia exacta se excluye y que una fecha y un importe inválidos quedan marcados.
3. En **Movimientos**, filtra Ingreso y Gasto; compara sus sumas con **Resumen**.
4. Comprueba que las filas incluidas, duplicadas y pendientes suman las filas que llegaron.

El saldo corresponde solo al ejemplo. No es una utilidad contable ni incluye impuestos. El caso se preparó con asistencia de IA y se comprobó con datos sintéticos.

## Verificar sin Excel

Con Python 3.8 o superior, desde la raíz del repositorio, ejecuta:

```sh
python3 verificar_demo.py
```

No necesita paquetes externos. Revisa las cinco hojas del ejemplo, contrasta
los movimientos y compara los totales calculados con los valores guardados
en **Resumen**. No recalcula fórmulas de Excel ni modifica el libro. El
verificador está hecho para el ejemplo ficticio, no para otros formatos.

Tres filas ilustran el resultado sin descargar el Excel:

| Origen | Fila | ID | Resultado |
| --- | ---: | --- | --- |
| Ventas | 5 | V3 | Copia exacta de la fila anterior; no se suma dos veces. |
| Ventas | 7 | V7 | Fecha inválida (`2026-13-01`); queda para revisión. |
| Gastos | 5 | G4 | Importe no numérico (`pendiente`); queda para revisión. |

Pruebas del verificador: `python3 -m unittest discover -s tests`.
