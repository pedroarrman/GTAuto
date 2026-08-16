'====================================================================================
' FUNCIÓN: EvaluarFechaEnFila
'
' OBJETIVO:
'   - Revisar la fecha de la columna G en la fila modificada.
'   - Si la fecha es anterior a hoy ? fuente roja.
'   - Si es hoy o posterior ? fuente negra.
'   - Si la celda está vacía ? fuente negra.
'
'====================================================================================
Public Sub EvaluarFechaEnFila(ByVal ws As Worksheet, ByVal fila As Long)

    Dim fecha As Variant
    Dim hoy As Date

    hoy = Date

    ' Obtener contenido de la celda en la columna G
    fecha = ws.Cells(fila, "G").Value

    '-------------------------------------------------------------
    ' CASO 1: Celda vacía ? volver a negro
    '-------------------------------------------------------------
    If Trim(fecha & "") = "" Then
        ws.Rows(fila).Font.Color = vbBlack
        Exit Sub
    End If

    '-------------------------------------------------------------
    ' CASO 2: No es una fecha ? no hacemos nada
    '-------------------------------------------------------------
    If Not IsDate(fecha) Then Exit Sub

    '-------------------------------------------------------------
    ' CASO 3: Fecha vencida ? fuente roja
    '-------------------------------------------------------------
    If CDate(fecha) < hoy Then
        ws.Rows(fila).Font.Color = vbRed

    '-------------------------------------------------------------
    ' CASO 4: Fecha futura o actual ? fuente negra
    '-------------------------------------------------------------
    Else
        ws.Rows(fila).Font.Color = vbBlack
    End If

End Sub

