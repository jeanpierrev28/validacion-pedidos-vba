#!/usr/bin/env python3
"""Construye excel/Validacion_Pedidos_BASE.xlsx (libro base con la hoja Instrucciones).

Las macros y las consultas de Power Query se instalan desde Excel con el modulo
macros/ModValidacionPedidos.bas (ver docs/PRUEBA_PASO_A_PASO.md).
Requiere: pip install openpyxl
"""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

RAIZ = Path(__file__).resolve().parent.parent
SALIDA = RAIZ / "excel" / "Validacion_Pedidos_BASE.xlsx"

AZUL = PatternFill("solid", fgColor="1F4E79")
BLANCO = Font(color="FFFFFF", bold=True)

wb = Workbook()
ws = wb.active
ws.title = "Instrucciones"
ws["A1"] = "Validación automática de pedidos · VBA + Power Query"
ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "Datos 100 % sintéticos. Requiere Excel de escritorio para Windows (2016+ o Microsoft 365)."

pasos = [
    ("0", "Preparar", "Descarga el repositorio. Si Windows bloquea el .bas o el .xlsx: clic derecho > Propiedades > Desbloquear."),
    ("1", "Instalar la macro", "Alt+F11 > Archivo > Importar archivo > macros/ModValidacionPedidos.bas. Cierra el editor."),
    ("2", "Guardar como .xlsm", "Archivo > Guardar como > 'Libro de Excel habilitado para macros (*.xlsm)'."),
    ("3", "Botones (opcional)", "Alt+F8 > CrearPanel > Ejecutar. Aparecen 4 botones a la derecha (columna H)."),
    ("4", "Importar", "Botón 'Importar pedidos' (o Alt+F8 > ImportarPedidos) y elige data/pedidos_diario.csv. Debe cargar 12 480 filas."),
    ("5", "Validar", "Botón 'Validar pedidos' (o ValidarPedidos). Se crean las hojas Resumen, Validacion y Duplicados."),
    ("6", "Verificar", "Botón 'Verificar' y elige data/verificacion_inyecciones.csv. Debe indicar 1 260 coincidencias y 'OK' en los 6 tipos."),
]
ws["A4"], ws["B4"], ws["C4"] = "Paso", "Acción", "Detalle"
for c in ("A4", "B4", "C4"):
    ws[c].fill, ws[c].font = AZUL, BLANCO
for i, (a, b, c) in enumerate(pasos, start=5):
    ws.cell(i, 1, a); ws.cell(i, 2, b); ws.cell(i, 3, c)
    ws.cell(i, 3).alignment = Alignment(wrap_text=True, vertical="top")

f = 5 + len(pasos) + 1
ws.cell(f, 1, "Resultados esperados con data/pedidos_diario.csv").font = Font(bold=True, size=12)
enc = ["Tipo de problema", "Filas esperadas"]
for j, t in enumerate(enc, start=2):
    c = ws.cell(f + 1, j, t); c.fill, c.font = AZUL, BLANCO
esperado = [("DUPLICADO", 480), ("DISTRITO_VACIO", 180), ("DEPARTAMENTO_FORMATO", 240),
            ("MONTO_INVALIDO", 96), ("FECHA_INCONSISTENTE", 84), ("ESTADO_FORMATO", 180)]
for i, (t, n) in enumerate(esperado, start=f + 2):
    ws.cell(i, 2, t); ws.cell(i, 3, n)
r = f + 2 + len(esperado)
ws.cell(r, 2, "Filas revisadas"); ws.cell(r, 3, 12480)
ws.cell(r + 1, 2, "Filas con al menos un problema"); ws.cell(r + 1, 3, 1235)
ws.cell(r + 2, 2, "Filas sin problemas (90,1 %)"); ws.cell(r + 2, 3, 11245)
ws.cell(r + 3, 2, "Total de hallazgos (suma por tipo)"); ws.cell(r + 3, 3, 1260)

ws.column_dimensions["A"].width = 8
ws.column_dimensions["B"].width = 36
ws.column_dimensions["C"].width = 95
ws.column_dimensions["H"].width = 30
for fila in range(5, 5 + len(pasos)):
    ws.row_dimensions[fila].height = 32

SALIDA.parent.mkdir(parents=True, exist_ok=True)
wb.save(SALIDA)
print("Generado:", SALIDA)
