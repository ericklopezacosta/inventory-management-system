# Inventario y ventas

Aplicación web personal desarrollada con asistencia de IA. Usa Google Apps Script y Google Sheets para gestionar existencias, ventas a crédito, cobros y cotizaciones. El stock se calcula a partir de los movimientos registrados.

## Preparar una demostración privada

1. Crea una hoja de cálculo de prueba. En Productos usa la primera fila como encabezado. Las columnas A, B, D y E contienen marca, sabor, costo y precio. Deja C libre.
2. En Movimientos reserva A:H para fecha, tipo, producto, cantidad, total, vendedor, pago y nota. Usa K para cliente. Deja la primera fila para títulos.
3. En Config coloca vendedores ficticios en A2:A5 y una clave de prueba en A10. Resumen es opcional y su celda B30 contiene la reinversión total.
4. Copia Code.gs e Index.html a Apps Script. Define SHEET_ID en las propiedades del script con el identificador de la hoja de prueba.
5. Prueba la aplicación web con acceso limitado a tu cuenta. La clave compartida no proporciona identificación individual.

Esta versión excluye datos comerciales, logos y la hoja original.