'-------------------------------------------------------------
' Procedimiento: ClasificarNacionalidad_ExcluyendoComparaciones
'
' Recorre todas las hojas excepto "COMPARACIONES", analiza la
' columna B y escribe "NACIONAL" o "EXTRANJERO" en la columna D.
'-------------------------------------------------------------
Sub ClasificarNacionalidad_ExcluyendoComparaciones()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim valor As String

    For Each ws In ThisWorkbook.Worksheets

        ' Saltar la hoja COMPARACIONES
        If UCase(ws.Name) = "COMPARACIONES" Then
            GoTo SiguienteHoja
        End If

        ' Última fila con datos en la columna B
        lastRow = ws.Cells(ws.Rows.count, "B").End(xlUp).Row

        ' Recorrer filas
        For i = 2 To lastRow

            valor = Trim(ws.Cells(i, "B").Value)

            ' Si la celda está vacía ? limpiar D
            If valor = "" Then
                ws.Cells(i, "D").Value = ""
                GoTo SiguienteFila
            End If

            ' Si cumple estructura DNI ? Nacional
            If Len(valor) >= 2 And IsNumeric(Left(valor, Len(valor) - 1)) Then

                If UCase(Right(valor, 1)) Like "[A-Z]" Then
                    ws.Cells(i, "D").Value = "NACIONAL"
                Else
                    ws.Cells(i, "D").Value = "EXTRANJERO"
                End If

            Else
                ' Si no cumple ? extranjero
                ws.Cells(i, "D").Value = "EXTRANJERO"
            End If

SiguienteFila:
        Next i

SiguienteHoja:
    Next ws

End Sub

