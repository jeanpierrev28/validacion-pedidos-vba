# Diccionario de datos: `pedidos_diario.csv`

Datos **100 % sintéticos** (semilla 2026). Simulan una descarga diaria de pedidos contra entrega de los últimos 14 días. 12 480 filas (12 000 pedidos + 480 duplicados inyectados).

| Columna | Tipo | Descripción |
|---|---|---|
| id_pedido | texto | Identificador único (`PED-0000001`) |
| fecha_pedido | fecha ISO | Fecha de registro |
| cliente_id | texto | Código anónimo de cliente (`CLI-00001`); sin nombres ni teléfonos |
| departamento / provincia / distrito | texto | Geografía pública del Perú (subconjunto) |
| producto | texto | Producto genérico ficticio |
| cantidad | entero | 1 a 3 |
| monto | decimal | Importe en soles (S/) |
| estado | texto | ENTREGADO · NO ENTREGADO · DEVUELTO · EN RUTA |
| motorizado | texto | Código anónimo (`MOT-001` a `MOT-040`) |
| fecha_entrega | fecha ISO | Vacía si el pedido está EN RUTA |

## Problemas de calidad inyectados a propósito

| Tipo | Filas | Cómo detectarlo |
|---|---|---|
| DUPLICADO | 480 | Misma clave: cliente_id + producto + fecha_pedido, distinto id_pedido (se marca como duplicado toda fila posterior a la primera por id_pedido) |
| DISTRITO_VACIO | 180 | distrito en blanco |
| DEPARTAMENTO_FORMATO | 240 | Minúsculas o espacios sobrantes |
| MONTO_INVALIDO | 96 | monto ≤ 0 |
| FECHA_INCONSISTENTE | 84 | fecha_entrega anterior a fecha_pedido |
| ESTADO_FORMATO | 180 | Variantes de escritura del estado |

`verificacion_inyecciones.csv` lista cada fila problemática, para comprobar que la macro detecta todo. Una misma fila puede tener más de un problema (por ejemplo, un duplicado con distrito vacío).

Regenerar: `python3 scripts/generar_datos.py` (resultado idéntico cada vez).
