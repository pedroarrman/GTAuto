Sub ActualizarFechasPorNombre()

    Dim wsTemp As Worksheet
    Dim wsComp As Worksheet
    Dim ultFilaTemp As Long, ultFilaComp As Long
    Dim i As Long, j As Long
    
    Dim nombreTemp As String, nombreComp As String
    Dim normTemp As String, normComp As String
    Dim limpio As String
    Dim palabras() As String
    Dim temp As String
    Dim a As Long, b As Long

    Set wsTemp = Sheets("TEMPOREROS")
    Set wsComp = Sheets("COMPARACIONES")
    
    ultFilaTemp = wsTemp.Cells(wsTemp.Rows.count, "A").End(xlUp).Row
    ultFilaComp = wsComp.Cells(wsComp.Rows.count, "A").End(xlUp).Row

    ' -----------------------------------------------------------
    ' TODO EL PROCESO EN UN SOLO SUB
    ' -----------------------------------------------------------

    For i = 2 To ultFilaTemp
        
        ' NORMALIZAR NOMBRE TEMPOREROS ===========================
        limpio = UCase(Trim(wsTemp.Cells(i, "A").Value))
        limpio = Replace(limpio, "Á", "A")
        limpio = Replace(limpio, "É", "E")
        limpio = Replace(limpio, "Í", "I")
        limpio = Replace(limpio, "Ó", "O")
        limpio = Replace(limpio, "Ú", "U")
        limpio = Replace(limpio, "Ü", "U")
        limpio = Replace(limpio, "Ñ", "N")
        limpio = Application.Trim(limpio)

        palabras = Split(limpio, " ")
        For a = LBound(palabras) To UBound(palabras) - 1
            For b = a + 1 To UBound(palabras)
                If palabras(b) < palabras(a) Then
                    temp = palabras(a)
                    palabras(a) = palabras(b)
                    palabras(b) = temp
                End If
            Next b
        Next a
        normTemp = Join(palabras, " ")

        ' ========================================================

        For j = 2 To ultFilaComp
            
            ' NORMALIZAR NOMBRE COMPARACIONES ====================
            limpio = UCase(Trim(wsComp.Cells(j, "A").Value))
            limpio = Replace(limpio, "Á", "A")
            limpio = Replace(limpio, "É", "E")
            limpio = Replace(limpio, "Í", "I")
            limpio = Replace(limpio, "Ó", "O")
            limpio = Replace(limpio, "Ú", "U")
            limpio = Replace(limpio, "Ü", "U")
            limpio = Replace(limpio, "Ñ", "N")
            limpio = Application.Trim(limpio)

            palabras = Split(limpio, " ")
            For a = LBound(palabras) To UBound(palabras) - 1
                For b = a + 1 To UBound(palabras)
                    If palabras(b) < palabras(a) Then
                        temp = palabras(a)
                        palabras(a) = palabras(b)
                        palabras(b) = temp
                    End If
                Next b
            Next a
            normComp = Join(palabras, " ")
            ' ====================================================

            ' SI COINCIDE EL NOMBRE Y C ESTÁ VACÍA ? RELLENAR
            If normTemp = normComp Then
                If Trim(wsTemp.Cells(i, "C").Value) = "" Then
                    wsTemp.Cells(i, "C").Value = wsComp.Cells(j, "D").Value
                End If
                Exit For
            End If

        Next j
    Next i

End Sub

