Sub ActualizarFechaAltaPorNombre()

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
    
    Dim cambios As Long   ' ? contador de modificaciones

    Set wsTemp = Sheets("TEMPOREROS")
    Set wsComp = Sheets("COMPARACIONES")
    
    ultFilaTemp = wsTemp.Cells(wsTemp.Rows.count, "A").End(xlUp).Row
    ultFilaComp = wsComp.Cells(wsComp.Rows.count, "A").End(xlUp).Row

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

            ' SI COINCIDE Y F ESTÁ VACÍA ? RELLENAR CON COMPARACIONES E
            If normTemp = normComp Then
                If Trim(wsTemp.Cells(i, "F").Value) = "" Then
                    wsTemp.Cells(i, "F").Value = wsComp.Cells(j, "E").Value
                    cambios = cambios + 1
                End If
                Exit For
            End If

        Next j
    Next i

    ' MENSAJE FINAL SEGÚN SI SE HA AÑADIDO INFO O NO
    If cambios > 0 Then
        MsgBox "REALIZADO CON ÉXITO. Se han añadido " & cambios & " valores.", vbInformation
    Else
        MsgBox "NO SE HA AÑADIDO NADA.", vbExclamation
    End If

End Sub

