Attribute VB_Name = "ModValidacionPedidos"
Option Explicit
'==============================================================================
' Validacion de pedidos (datos sinteticos) - Jean Pierre Vasquez Aniceto
'
' Macros (Alt+F8):
'   ImportarPedidos            Importa el CSV con Power Query
'   ValidarPedidos             Aplica las 6 reglas y arma los reportes
'   VerificarContraReferencia  Compara con la lista de errores inyectados
'   EjecutarTodo               Importa y valida en un clic
'   CrearPanel                 Agrega botones a la hoja Instrucciones
'
' Reglas
'   DUPLICADO             mismo cliente + producto + fecha_pedido; se marca desde
'                         la segunda fila (por id_pedido)
'   DISTRITO_VACIO        distrito en blanco
'   DEPARTAMENTO_FORMATO  departamento distinto de su version estandarizada
'   MONTO_INVALIDO        monto vacio, no numerico o <= 0
'   FECHA_INCONSISTENTE   fecha_entrega anterior a fecha_pedido
'   ESTADO_FORMATO        estado distinto de su version estandarizada
'
' Probado en Excel de escritorio para Windows (usa Power Query).
'==============================================================================

Private Const HOJA_DATOS As String = "Datos"
Private Const HOJA_VALID As String = "Validacion"
Private Const HOJA_RESUMEN As String = "Resumen"
Private Const HOJA_DUP As String = "Duplicados"
Private Const HOJA_VERIF As String = "Verificacion"
Private Const HOJA_INSTR As String = "Instrucciones"
Private Const TABLA_DATOS As String = "tblPedidos"

Private Const T_DUP As String = "DUPLICADO"
Private Const T_DIST As String = "DISTRITO_VACIO"
Private Const T_DEP As String = "DEPARTAMENTO_FORMATO"
Private Const T_MONTO As String = "MONTO_INVALIDO"
Private Const T_FECHA As String = "FECHA_INCONSISTENTE"
Private Const T_EST As String = "ESTADO_FORMATO"

' Hallazgos de la ultima validacion (id, tipo, detalle, fila en Datos)
Private mH() As Variant
Private mK As Long

'------------------------------------------------------------------------------
' PROCEDIMIENTOS PUBLICOS
'------------------------------------------------------------------------------

Public Sub EjecutarTodo()
    ' Importa y valida en un solo paso.
    Dim ruta As String
    ruta = PedirArchivo("Selecciona pedidos_diario.csv")
    If Len(ruta) = 0 Then Exit Sub
    ImportarDesdeRuta ruta
    ValidarPedidos
End Sub

Public Sub ImportarPedidos()
    ' Crea las consultas de Power Query y carga tblPedidos en la hoja Datos.
    Dim ruta As String
    ruta = PedirArchivo("Selecciona pedidos_diario.csv")
    If Len(ruta) = 0 Then Exit Sub
    ImportarDesdeRuta ruta
    MsgBox "Importacion lista: " & Format(ThisWorkbook.Worksheets(HOJA_DATOS) _
        .ListObjects(TABLA_DATOS).ListRows.Count, "#,##0") & " filas en la hoja '" & _
        HOJA_DATOS & "'." & vbCrLf & "Siguiente: ValidarPedidos.", vbInformation, _
        "Importacion"
End Sub

Public Sub ValidarPedidos()
    ' Aplica las 6 reglas y genera las hojas Validacion, Resumen y Duplicados.
    Dim lo As ListObject
    Dim datos As Variant
    Dim n As Long, i As Long
    Dim cId As Long, cFp As Long, cCli As Long, cProd As Long, cDep As Long
    Dim cDist As Long, cMonto As Long, cEst As Long, cFe As Long
    Dim cDepStd As Long, cEstStd As Long
    Dim dMin As Object, dCnt As Object, dTot As Object, dDup As Object, dFilas As Object
    Dim clave As String, id As String, dep As String, v As Variant, fe As Variant
    Dim cont(1 To 6) As Long
    Dim k As Variant

    On Error Resume Next
    Set lo = ThisWorkbook.Worksheets(HOJA_DATOS).ListObjects(TABLA_DATOS)
    On Error GoTo 0
    If lo Is Nothing Then
        MsgBox "No existe la tabla " & TABLA_DATOS & ". Ejecuta primero ImportarPedidos.", _
            vbExclamation, "Falta importar"
        Exit Sub
    End If
    If lo.DataBodyRange Is Nothing Then
        MsgBox "La tabla esta vacia.", vbExclamation: Exit Sub
    End If

    On Error GoTo Fallo
    Application.ScreenUpdating = False
    datos = lo.DataBodyRange.Value2
    n = UBound(datos, 1)

    cId = ColIdx(lo, "id_pedido"): cFp = ColIdx(lo, "fecha_pedido")
    cCli = ColIdx(lo, "cliente_id"): cProd = ColIdx(lo, "producto")
    cDep = ColIdx(lo, "departamento"): cDist = ColIdx(lo, "distrito")
    cMonto = ColIdx(lo, "monto"): cEst = ColIdx(lo, "estado")
    cFe = ColIdx(lo, "fecha_entrega")
    cDepStd = ColIdx(lo, "departamento_std"): cEstStd = ColIdx(lo, "estado_std")

    ReDim mH(1 To n * 6, 1 To 4)
    mK = 0
    Set dMin = CreateObject("Scripting.Dictionary")   ' clave -> menor id_pedido
    Set dCnt = CreateObject("Scripting.Dictionary")   ' clave -> filas con esa clave
    Set dTot = CreateObject("Scripting.Dictionary")   ' departamento -> pedidos
    Set dDup = CreateObject("Scripting.Dictionary")   ' departamento -> duplicados
    Set dFilas = CreateObject("Scripting.Dictionary") ' id con al menos un problema

    ' Pasada 1: grupos de duplicados
    For i = 1 To n
        clave = CStr(datos(i, cCli)) & "|" & CStr(datos(i, cProd)) & "|" & CStr(datos(i, cFp))
        id = CStr(datos(i, cId))
        If Not dMin.Exists(clave) Then
            dMin.Add clave, id
            dCnt.Add clave, 1
        Else
            dCnt(clave) = dCnt(clave) + 1
            If id < dMin(clave) Then dMin(clave) = id
        End If
    Next i

    ' Pasada 2: reglas fila por fila
    For i = 1 To n
        id = CStr(datos(i, cId))
        dep = CStr(datos(i, cDepStd))
        If Len(dep) = 0 Then dep = "(SIN DEPARTAMENTO)"
        If dTot.Exists(dep) Then dTot(dep) = dTot(dep) + 1 Else dTot.Add dep, 1

        ' 1) Duplicado
        clave = CStr(datos(i, cCli)) & "|" & CStr(datos(i, cProd)) & "|" & CStr(datos(i, cFp))
        If id <> dMin(clave) Then
            Anotar id, T_DUP, "Misma clave que " & dMin(clave), i + 1, dFilas, cont, 1
            If dDup.Exists(dep) Then dDup(dep) = dDup(dep) + 1 Else dDup.Add dep, 1
        End If

        ' 2) Distrito vacio
        If Len(Trim$(CStr(datos(i, cDist)))) = 0 Then _
            Anotar id, T_DIST, "distrito en blanco", i + 1, dFilas, cont, 2

        ' 3) Departamento con formato inconsistente
        If StrComp(CStr(datos(i, cDep)), CStr(datos(i, cDepStd)), vbBinaryCompare) <> 0 Then _
            Anotar id, T_DEP, "'" & CStr(datos(i, cDep)) & "' -> '" & CStr(datos(i, cDepStd)) & "'", _
                i + 1, dFilas, cont, 3

        ' 4) Monto invalido
        v = datos(i, cMonto)
        If IsEmpty(v) Then
            Anotar id, T_MONTO, "monto vacio", i + 1, dFilas, cont, 4
        ElseIf Not IsNumeric(v) Then
            Anotar id, T_MONTO, "monto no numerico", i + 1, dFilas, cont, 4
        ElseIf CDbl(v) <= 0 Then
            Anotar id, T_MONTO, "monto = " & CStr(v), i + 1, dFilas, cont, 4
        End If

        ' 5) Fecha de entrega anterior a la de pedido
        fe = datos(i, cFe)
        If Not IsEmpty(fe) And IsNumeric(fe) And IsNumeric(datos(i, cFp)) Then
            If CDbl(fe) < CDbl(datos(i, cFp)) Then _
                Anotar id, T_FECHA, "entrega " & Format(CDbl(fe), "yyyy-mm-dd") & " < pedido " & _
                    Format(CDbl(datos(i, cFp)), "yyyy-mm-dd"), i + 1, dFilas, cont, 5
        End If

        ' 6) Estado con formato inconsistente
        If StrComp(CStr(datos(i, cEst)), CStr(datos(i, cEstStd)), vbBinaryCompare) <> 0 Then _
            Anotar id, T_EST, "'" & CStr(datos(i, cEst)) & "' -> '" & CStr(datos(i, cEstStd)) & "'", _
                i + 1, dFilas, cont, 6
    Next i

    EscribirValidacion
    EscribirResumen n, dFilas.Count, cont
    EscribirDuplicados dTot, dDup, dCnt

    Application.ScreenUpdating = True
    ThisWorkbook.Worksheets(HOJA_RESUMEN).Activate
    MsgBox "Validacion terminada." & vbCrLf & _
        Format(n, "#,##0") & " filas revisadas, " & Format(mK, "#,##0") & " hallazgos en " & _
        Format(dFilas.Count, "#,##0") & " filas." & vbCrLf & _
        "Revisa las hojas Resumen, Validacion y Duplicados.", vbInformation, "Validacion"
    Exit Sub
Fallo:
    Application.ScreenUpdating = True
    MsgBox "Error en la validacion: " & Err.Description, vbCritical, "Validacion"
End Sub

Public Sub VerificarContraReferencia()
    ' Compara lo detectado con verificacion_inyecciones.csv.
    Dim ruta As String, linea As String, key As String, tipo As String
    Dim ff As Integer, pos As Long, i As Long, j As Long
    Dim dExp As Object, dDet As Object
    Dim wsV As Worksheet, ws As Worksheet, ult As Long, arr As Variant
    Dim tipos As Variant, e(1 To 6) As Long, d(1 To 6) As Long, m(1 To 6) As Long
    Dim k As Variant, t As Long
    Dim totE As Long, totD As Long, totM As Long

    On Error Resume Next
    Set wsV = ThisWorkbook.Worksheets(HOJA_VALID)
    On Error GoTo 0
    If wsV Is Nothing Then
        MsgBox "Ejecuta primero ValidarPedidos.", vbExclamation: Exit Sub
    End If

    ruta = PedirArchivo("Selecciona verificacion_inyecciones.csv")
    If Len(ruta) = 0 Then Exit Sub

    Set dExp = CreateObject("Scripting.Dictionary")
    Set dDet = CreateObject("Scripting.Dictionary")
    tipos = ListaTipos()

    ff = FreeFile
    Open ruta For Input As #ff
    If Not EOF(ff) Then Line Input #ff, linea            ' encabezado
    Do While Not EOF(ff)
        Line Input #ff, linea
        pos = InStr(linea, ",")
        If pos > 0 Then dExp(Trim$(Left$(linea, pos - 1)) & "|" & Trim$(Mid$(linea, pos + 1))) = True
    Loop
    Close #ff

    ult = wsV.Cells(wsV.Rows.Count, 1).End(xlUp).Row
    If ult >= 2 Then
        arr = wsV.Range("A2:B" & ult).Value2
        For i = 1 To UBound(arr, 1)
            dDet(CStr(arr(i, 1)) & "|" & CStr(arr(i, 2))) = True
        Next i
    End If

    For Each k In dExp.Keys
        tipo = Mid$(CStr(k), InStr(CStr(k), "|") + 1)
        t = IndiceTipo(tipo)
        If t > 0 Then
            e(t) = e(t) + 1
            If dDet.Exists(CStr(k)) Then m(t) = m(t) + 1
        End If
    Next k
    For Each k In dDet.Keys
        t = IndiceTipo(Mid$(CStr(k), InStr(CStr(k), "|") + 1))
        If t > 0 Then d(t) = d(t) + 1
    Next k

    Set ws = NuevaHoja(HOJA_VERIF)
    ws.Range("A1").Value = "Verificacion contra errores inyectados"
    ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Size = 14
    ws.Range("A3:G3").Value = Array("Tipo de error", "Inyectados", "Detectados", "Coinciden", _
        "Faltantes", "Sobrantes", "Estado")
    For t = 1 To 6
        ws.Cells(3 + t, 1).Value = tipos(t - 1)
        ws.Cells(3 + t, 2).Value = e(t)
        ws.Cells(3 + t, 3).Value = d(t)
        ws.Cells(3 + t, 4).Value = m(t)
        ws.Cells(3 + t, 5).Value = e(t) - m(t)
        ws.Cells(3 + t, 6).Value = d(t) - m(t)
        ws.Cells(3 + t, 7).Value = IIf(e(t) = m(t) And d(t) = m(t), "OK", "REVISAR")
        totE = totE + e(t): totD = totD + d(t): totM = totM + m(t)
    Next t
    ws.Cells(10, 1).Value = "TOTAL"
    ws.Cells(10, 2).Value = totE: ws.Cells(10, 3).Value = totD: ws.Cells(10, 4).Value = totM
    ws.Cells(10, 5).Value = totE - totM: ws.Cells(10, 6).Value = totD - totM
    ws.Cells(10, 7).Value = IIf(totE = totM And totD = totM, "OK", "REVISAR")
    ws.Range("A10:G10").Font.Bold = True
    FormatoEncabezado ws.Range("A3:G3")
    ws.Columns("A:G").AutoFit
    ws.Activate
    MsgBox "Inyectados: " & totE & " | Detectados: " & totD & " | Coinciden: " & totM & vbCrLf & _
        IIf(totE = totM And totD = totM, "Resultado: OK (los 6 tipos coinciden).", _
        "Resultado: REVISAR diferencias en la hoja Verificacion."), vbInformation, "Verificacion"
End Sub

Public Sub CrearPanel()
    ' Botones de ejecucion en la hoja Instrucciones.
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(HOJA_INSTR)
    On Error GoTo 0
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets(1)
    Do While ws.Buttons.Count > 0
        ws.Buttons(1).Delete
    Loop
    AgregarBoton ws, "Importar pedidos", "ImportarPedidos", 1
    AgregarBoton ws, "Validar pedidos", "ValidarPedidos", 2
    AgregarBoton ws, "Verificar (opcional)", "VerificarContraReferencia", 3
    AgregarBoton ws, "Importar y validar", "EjecutarTodo", 4
    MsgBox "Botones creados en la hoja '" & ws.Name & "'.", vbInformation
End Sub

'------------------------------------------------------------------------------
' POWER QUERY (consultas integradas en el libro)
'------------------------------------------------------------------------------

Private Sub ImportarDesdeRuta(ByVal ruta As String)
    Dim ws As Worksheet, lo As ListObject
    On Error GoTo Fallo
    Application.ScreenUpdating = False
    LimpiarConsultas
    ThisWorkbook.Queries.Add Name:="Pedidos_Raw", Formula:=MPedidosRaw(ruta)
    ThisWorkbook.Queries.Add Name:="Pedidos", Formula:=MPedidos()
    Set ws = NuevaHoja(HOJA_DATOS)
    Set lo = ws.ListObjects.Add(SourceType:=0, Source:= _
        "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=Pedidos;Extended Properties=""""", _
        Destination:=ws.Range("A1"))
    lo.Name = TABLA_DATOS
    With lo.QueryTable
        .CommandType = xlCmdSql
        .CommandText = Array("SELECT * FROM [Pedidos]")
        .BackgroundQuery = False
        .PreserveColumnInfo = True
        .Refresh BackgroundQuery:=False
    End With
    ws.Columns.AutoFit
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
    Application.ScreenUpdating = True
    Exit Sub
Fallo:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Error al importar con Power Query: " & Err.Description, vbCritical, "Importacion"
End Sub

Private Function MPedidosRaw(ByVal ruta As String) As String
    ' M: lee el CSV con todo como texto.
    Dim s As String
    s = "let" & vbCrLf
    s = s & Q("  Origen = Csv.Document(File.Contents('") & Replace(ruta, """", """""") & _
        Q("'), [Delimiter=',', Encoding=65001, QuoteStyle=QuoteStyle.Csv]),") & vbCrLf
    s = s & "  Encabezados = Table.PromoteHeaders(Origen, [PromoteAllScalars=true])," & vbCrLf
    s = s & Q("  SinBOM = Table.TransformColumnNames(Encabezados, each Text.Trim(Text.Replace(_, '#(feff)', ''))),") & vbCrLf
    s = s & Q("  Vacios = Table.ReplaceValue(SinBOM, '', null, Replacer.ReplaceValue, Table.ColumnNames(SinBOM)),") & vbCrLf
    s = s & "  Texto = Table.TransformColumnTypes(Vacios, List.Transform(Table.ColumnNames(Vacios), each {_, type text}))" & vbCrLf
    s = s & "in" & vbCrLf & "  Texto"
    MPedidosRaw = s
End Function

Private Function MPedidos() As String
    ' M: agrega columnas estandarizadas (conserva las originales) y asigna tipos.
    Dim s As String
    s = "let" & vbCrLf
    s = s & "  Origen = Pedidos_Raw," & vbCrLf
    s = s & Q("  DepStd = Table.AddColumn(Origen, 'departamento_std', each Text.Upper(Text.Trim([departamento])), type text),") & vbCrLf
    s = s & Q("  EstStd = Table.AddColumn(DepStd, 'estado_std', each Text.Upper(Text.Trim([estado])), type text),") & vbCrLf
    s = s & Q("  Tipos = Table.TransformColumnTypes(EstStd, {{'fecha_pedido', type date}, {'fecha_entrega', type date}, {'cantidad', Int64.Type}, {'monto', type number}}, 'en-US')") & vbCrLf
    s = s & "in" & vbCrLf & "  Tipos"
    MPedidos = s
End Function

Private Sub LimpiarConsultas()
    Dim i As Long
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(HOJA_DATOS).Delete
    For i = ThisWorkbook.Connections.Count To 1 Step -1
        If InStr(1, ThisWorkbook.Connections(i).Name, "Pedidos", vbTextCompare) > 0 Then _
            ThisWorkbook.Connections(i).Delete
    Next i
    ThisWorkbook.Queries("Pedidos").Delete
    ThisWorkbook.Queries("Pedidos_Raw").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
End Sub

'------------------------------------------------------------------------------
' REPORTES
'------------------------------------------------------------------------------

Private Sub EscribirValidacion()
    Dim ws As Worksheet, out() As Variant, i As Long
    Set ws = NuevaHoja(HOJA_VALID)
    ws.Range("A1:D1").Value = Array("id_pedido", "tipo_problema", "detalle", "fila_en_Datos")
    If mK > 0 Then
        ReDim out(1 To mK, 1 To 4)
        For i = 1 To mK
            out(i, 1) = mH(i, 1): out(i, 2) = mH(i, 2): out(i, 3) = mH(i, 3): out(i, 4) = mH(i, 4)
        Next i
        ws.Range("A2").Resize(mK, 4).Value = out
    End If
    FormatoEncabezado ws.Range("A1:D1")
    ws.Columns("A:D").AutoFit
    ws.Range("A1:D1").AutoFilter
End Sub

Private Sub EscribirResumen(ByVal n As Long, ByVal conProblema As Long, cont() As Long)
    Dim ws As Worksheet, tipos As Variant, reglas As Variant, t As Long, co As ChartObject
    Set ws = NuevaHoja(HOJA_RESUMEN)
    tipos = ListaTipos()
    reglas = Array("Misma clave cliente + producto + fecha_pedido (se marca la 2da fila en adelante)", _
        "distrito en blanco", "departamento distinto de su version estandarizada", _
        "monto vacio, no numerico o <= 0", "fecha_entrega anterior a fecha_pedido", _
        "estado distinto de su version estandarizada")
    ws.Range("A1").Value = "Resumen de calidad de datos - pedidos"
    ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Size = 14
    ws.Range("A3").Value = "Filas revisadas":                 ws.Range("B3").Value = n
    ws.Range("A4").Value = "Filas con al menos un problema":  ws.Range("B4").Value = conProblema
    ws.Range("A5").Value = "Filas sin problemas":             ws.Range("B5").Value = n - conProblema
    ws.Range("A6").Value = "% de filas sin problemas":        ws.Range("B6").Value = (n - conProblema) / n
    ws.Range("B6").NumberFormat = "0.0%"
    ws.Range("B3:B5").NumberFormat = "#,##0"
    ws.Range("A8:D8").Value = Array("Tipo de problema", "Filas", "% del total", "Regla aplicada")
    For t = 1 To 6
        ws.Cells(8 + t, 1).Value = tipos(t - 1)
        ws.Cells(8 + t, 2).Value = cont(t)
        ws.Cells(8 + t, 3).Value = cont(t) / n
        ws.Cells(8 + t, 4).Value = reglas(t - 1)
    Next t
    ws.Range("B9:B14").NumberFormat = "#,##0"
    ws.Range("C9:C14").NumberFormat = "0.00%"
    ws.Range("A15").Value = "Nota: una fila puede tener mas de un problema; por eso los hallazgos suman mas que las filas afectadas."
    ws.Range("A15").Font.Italic = True
    FormatoEncabezado ws.Range("A8:D8")
    ws.Range("A3:A6").Font.Bold = True
    ws.Columns("A").ColumnWidth = 34: ws.Columns("B:C").ColumnWidth = 14: ws.Columns("D").ColumnWidth = 72
    On Error Resume Next
    Set co = ws.ChartObjects.Add(ws.Range("A17").Left, ws.Range("A17").Top, 520, 260)
    co.Chart.ChartType = xlBarClustered
    co.Chart.SetSourceData ws.Range("A8:B14")
    co.Chart.HasTitle = True
    co.Chart.ChartTitle.Text = "Hallazgos por tipo de problema"
    co.Chart.HasLegend = False
    On Error GoTo 0
End Sub

Private Sub EscribirDuplicados(dTot As Object, dDup As Object, dCnt As Object)
    Dim ws As Worksheet, claves() As String, vals() As Long, i As Long, j As Long
    Dim k As Variant, c As Long, tmpS As String, tmpL As Long
    Dim g2 As Long, g3 As Long, g4 As Long, s2 As Long, s3 As Long, s4 As Long, fila As Long
    Set ws = NuevaHoja(HOJA_DUP)
    ws.Range("A1").Value = "Duplicados por departamento y por frecuencia"
    ws.Range("A1").Font.Bold = True: ws.Range("A1").Font.Size = 14

    ' Tabla A: por departamento (ordenada por duplicados, de mayor a menor)
    ws.Range("A3:D3").Value = Array("Departamento", "Pedidos", "Duplicados", "% duplicados")
    If dTot.Count > 0 Then
        ReDim claves(1 To dTot.Count): ReDim vals(1 To dTot.Count)
        i = 0
        For Each k In dTot.Keys
            i = i + 1: claves(i) = CStr(k)
            If dDup.Exists(CStr(k)) Then vals(i) = dDup(CStr(k)) Else vals(i) = 0
        Next k
        For i = 1 To UBound(claves) - 1
            For j = i + 1 To UBound(claves)
                If vals(j) > vals(i) Then
                    tmpS = claves(i): claves(i) = claves(j): claves(j) = tmpS
                    tmpL = vals(i): vals(i) = vals(j): vals(j) = tmpL
                End If
            Next j
        Next i
        For i = 1 To UBound(claves)
            ws.Cells(3 + i, 1).Value = claves(i)
            ws.Cells(3 + i, 2).Value = dTot(claves(i))
            ws.Cells(3 + i, 3).Value = vals(i)
            ws.Cells(3 + i, 4).Value = vals(i) / dTot(claves(i))
        Next i
        ws.Range(ws.Cells(4, 4), ws.Cells(3 + UBound(claves), 4)).NumberFormat = "0.00%"
        ws.Range(ws.Cells(4, 2), ws.Cells(3 + UBound(claves), 3)).NumberFormat = "#,##0"
        fila = 3 + UBound(claves) + 3
    Else
        fila = 6
    End If
    FormatoEncabezado ws.Range("A3:D3")

    ' Tabla B: por frecuencia (cuantas veces se repite una misma clave)
    For Each k In dCnt.Keys
        c = dCnt(k)
        If c = 2 Then
            g2 = g2 + 1: s2 = s2 + 1
        ElseIf c = 3 Then
            g3 = g3 + 1: s3 = s3 + 2
        ElseIf c >= 4 Then
            g4 = g4 + 1: s4 = s4 + (c - 1)
        End If
    Next k
    ws.Cells(fila, 1).Resize(1, 3).Value = Array("Frecuencia de repeticion", "Grupos", "Filas sobrantes")
    FormatoEncabezado ws.Cells(fila, 1).Resize(1, 3)
    ws.Cells(fila + 1, 1).Resize(1, 3).Value = Array("2 registros (1 duplicado)", g2, s2)
    ws.Cells(fila + 2, 1).Resize(1, 3).Value = Array("3 registros (2 duplicados)", g3, s3)
    ws.Cells(fila + 3, 1).Resize(1, 3).Value = Array("4 o mas registros", g4, s4)
    ws.Columns("A").ColumnWidth = 30: ws.Columns("B:D").ColumnWidth = 16
End Sub

'------------------------------------------------------------------------------
' UTILIDADES
'------------------------------------------------------------------------------

Private Sub Anotar(ByVal id As String, ByVal tipo As String, ByVal detalle As String, _
                   ByVal fila As Long, dFilas As Object, cont() As Long, ByVal idx As Long)
    mK = mK + 1
    mH(mK, 1) = id: mH(mK, 2) = tipo: mH(mK, 3) = detalle: mH(mK, 4) = fila
    cont(idx) = cont(idx) + 1
    If Not dFilas.Exists(id) Then dFilas.Add id, True
End Sub

Private Function ColIdx(lo As ListObject, ByVal nombre As String) As Long
    Dim r As Variant
    r = Application.Match(nombre, lo.HeaderRowRange, 0)
    If IsError(r) Then Err.Raise vbObjectError + 1000, , "No se encontro la columna '" & nombre & "' en la tabla."
    ColIdx = CLng(r)
End Function

Private Function ListaTipos() As Variant
    ListaTipos = Array(T_DUP, T_DIST, T_DEP, T_MONTO, T_FECHA, T_EST)
End Function

Private Function IndiceTipo(ByVal tipo As String) As Long
    Dim t As Variant, i As Long
    i = 0
    For Each t In ListaTipos()
        i = i + 1
        If StrComp(CStr(t), tipo, vbBinaryCompare) = 0 Then IndiceTipo = i: Exit Function
    Next t
    IndiceTipo = 0
End Function

Private Function Q(ByVal s As String) As String
    ' Convierte comillas simples en dobles (facilita escribir codigo M dentro de VBA).
    Q = Replace(s, "'", Chr$(34))
End Function

Private Function PedirArchivo(ByVal titulo As String) As String
    Dim v As Variant
    v = Application.GetOpenFilename("Archivos CSV (*.csv),*.csv", , titulo)
    If VarType(v) = vbBoolean Then PedirArchivo = "" Else PedirArchivo = CStr(v)
End Function

Private Function NuevaHoja(ByVal nombre As String) As Worksheet
    Dim ws As Worksheet
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets(nombre).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = nombre
    Set NuevaHoja = ws
End Function

Private Sub FormatoEncabezado(rng As Range)
    With rng
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
    End With
End Sub

Private Sub AgregarBoton(ws As Worksheet, ByVal texto As String, ByVal macro As String, ByVal pos As Long)
    Dim b As Button
    Set b = ws.Buttons.Add(ws.Range("H3").Left, ws.Range("H3").Top + (pos - 1) * 34, 220, 28)
    b.Caption = texto
    b.OnAction = macro
End Sub
