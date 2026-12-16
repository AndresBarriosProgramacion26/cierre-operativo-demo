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
