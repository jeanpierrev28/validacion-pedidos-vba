# Prueba paso a paso

Requisitos: Excel de escritorio para Windows (2016 o superior / Microsoft 365) con Power Query. No funciona en Excel para Mac ni en Excel web.

## A. Instalación (una sola vez, ~2 min)
1. Abre `excel/Validacion_Pedidos_BASE.xlsx`. Si Windows lo bloquea: clic derecho en el archivo > Propiedades > **Desbloquear** (haz lo mismo con el `.bas`).
2. `Alt+F11` > **Archivo > Importar archivo…** > `macros/ModValidacionPedidos.bas`. Cierra el editor.
3. **Guardar como** `Validacion_Pedidos.xlsm` (tipo: *Libro de Excel habilitado para macros*).
4. *(Opcional)* `Alt+F8` > `CrearPanel` > Ejecutar: aparecen 4 botones (Importar pedidos, Validar pedidos, Verificar, Importar y validar) en la hoja Instrucciones.

## B. Ejecución
| # | Acción | Resultado esperado |
|---|---|---|
| 1 | `ImportarPedidos` > elige `data/pedidos_diario.csv` | Hoja **Datos** con tabla `tblPedidos`: **12 480 filas**, 14 columnas (12 originales + `departamento_std` y `estado_std`) |
| 2 | `ValidarPedidos` | Hojas **Resumen**, **Validacion** y **Duplicados** |
| 3 | `VerificarContraReferencia` > elige `data/verificacion_inyecciones.csv` | Hoja **Verificacion**: 1 260 inyectados = 1 260 detectados, `OK` en los 6 tipos |

`EjecutarTodo` importa y valida seguidos. Para ver las consultas: pestaña **Datos > Consultas y conexiones** (`Pedidos_Raw` y `Pedidos`); el código M está en `powerquery/`.

## C. Qué debe mostrar la hoja Resumen
| Tipo de problema | Filas esperadas |
|---|---|
| DUPLICADO | 480 |
| DISTRITO_VACIO | 180 |
| DEPARTAMENTO_FORMATO | 240 |
| MONTO_INVALIDO | 96 |
| FECHA_INCONSISTENTE | 84 |
| ESTADO_FORMATO | 180 |

Filas revisadas: 12 480 · con al menos un problema: 1 235 · sin problemas: 11 245 (90,1 %). Los hallazgos suman 1 260 porque una fila puede tener más de un problema.

Hoja **Duplicados**: 8 departamentos; Lima 252 duplicados de 6 819 pedidos (3,70 %), La Libertad 53, Lambayeque 44, Piura 42, Arequipa 40, Cusco 20, Junín 19, Áncash 10. Frecuencia: 480 grupos de 2 registros (sin grupos de 3 o más).

## D. Validar cada tipo de error a mano (1 caso por tipo)
Busca el `id_pedido` en la hoja **Datos** (`Ctrl+B`) y comprueba que aparece en **Validacion** con el tipo indicado.

| Tipo | id_pedido | Qué verás en Datos |
|---|---|---|
| DEPARTAMENTO_FORMATO | PED-0000012 | departamento `" lima "` (minúsculas y espacios); `departamento_std` = `LIMA` |
| DISTRITO_VACIO | PED-0000024 | distrito en blanco |
| ESTADO_FORMATO | PED-0000060 | estado `"ENTREGADO "` (espacio al final) |
| MONTO_INVALIDO | PED-0000064 | monto `-119,8` |
| FECHA_INCONSISTENTE | PED-0000267 | pedido 2026-03-07, entrega 2026-03-05 |
| DUPLICADO | PED-0012001 | misma clave (CLI-01687 + Lampara LED + 2026-03-08) que PED-0000344; se marca la segunda |

## E. Solución de problemas
- **"Las macros se han deshabilitado"**: Archivo > Opciones > Centro de confianza > Configuración de macros > *Deshabilitar con notificación* y pulsa *Habilitar contenido* al abrir.
- **Error al importar (importación)**: confirma que el archivo es `pedidos_diario.csv` y que no está abierto en otro programa. Si Power Query pide *niveles de privacidad*, elige *Ignorar* o *Organizacional* para este libro.
- **Números con coma o punto decimal distintos**: la consulta lee con cultura `en-US`, por lo que no depende de la configuración regional.
- **Reiniciar**: volver a ejecutar ImportarPedidos reemplaza las consultas y la hoja Datos.
