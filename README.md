# Validación automática de pedidos con VBA y Power Query

> **BORRADOR, no publicar hasta la aprobación final.**

Automatizo la validación de una descarga diaria de pedidos (más de 12 000 filas) con Power Query y una macro de VBA. Detecta duplicados y otros 5 tipos de errores de calidad, y genera reportes en un clic.

*Datos 100 % sintéticos, generados con Python (semilla fija). El caso se inspira en un problema real de mi experiencia, sin datos de ninguna empresa.*

## Resultado
| | |
|---|---|
| Filas revisadas | 12 480 |
| Filas con al menos un problema | 1 235 (9,9 %) |
| Hallazgos detectados | 1 260 en 6 tipos de error |
| Verificación contra los errores inyectados | 1 260 de 1 260, sin faltantes ni sobrantes |

Probado en Excel de escritorio (Windows); los resultados se repiten en cada ejecución.

![Resumen de calidad](docs/img/01_resumen.png)

| Duplicados por departamento y frecuencia | Verificación |
|---|---|
| ![Duplicados](docs/img/02_duplicados.png) | ![Verificación](docs/img/03_verificacion.png) |

## Qué hace
1. **Power Query** importa el CSV, estandariza departamento y estado en columnas nuevas (conserva las originales) y asigna tipos de dato.
2. **La macro** (`macros/ModValidacionPedidos.bas`) aplica 6 reglas:

| Error | Regla |
|---|---|
| Duplicado | Mismo cliente + producto + fecha de pedido; se marca desde la segunda fila |
| Distrito vacío | Distrito en blanco |
| Formato de departamento | Distinto de su versión estandarizada |
| Monto inválido | Vacío, no numérico o menor o igual a 0 |
| Fecha inconsistente | Entrega anterior al pedido |
| Formato de estado | Distinto de su versión estandarizada |

3. **Reportes automáticos:** *Resumen* (con gráfico), *Validacion* (detalle por fila) y *Duplicados*.
4. **Verificación:** compara los hallazgos con `verificacion_inyecciones.csv`.

## Cómo probarlo
Guía con instalación, resultados esperados y un caso manual por tipo de error: [`docs/PRUEBA_PASO_A_PASO.md`](docs/PRUEBA_PASO_A_PASO.md).

Para regenerar los datos y el libro base:
```bash
python3 scripts/generar_datos.py
python3 scripts/construir_libro_base.py   # requiere openpyxl
```

## Estructura
`data/` CSV y diccionario de datos · `macros/` módulo VBA · `powerquery/` código M · `excel/` libro base · `scripts/` generadores · `docs/` guía y capturas

## Limitaciones
- Datos simulados: no representan la distribución ni los volúmenes de una empresa real.
- Requiere Excel de escritorio para Windows (Power Query y `Scripting.Dictionary`).
- La clave de duplicados es simple; en un caso real se ajustaría al negocio.

**Autor:** Jean Pierre Vásquez Aniceto · [LinkedIn](https://www.linkedin.com/in/jeanpierrevasquezaniceto) · Código con licencia MIT.
