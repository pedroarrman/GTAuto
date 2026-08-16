Sub RellenarFechasReconocimiento()

    Dim wsTemp As Worksheet
    Dim wsComp As Worksheet
    Dim ultFilaTemp As Long
    Dim ultFilaComp As Long
    Dim i As Long, r As Long
    Dim dni As String
    
    Set wsTemp = ThisWorkbook.Sheets("TEMPOREROS")
    Set wsComp = ThisWorkbook.Sheets("COMPARACIONES")
    
    ' Últimas filas
    ultFilaTemp = wsTemp.Cells(wsTemp.Rows.count, "B").End(xlUp).Row
    ultFilaComp = wsComp.Cells(wsComp.Rows.count, "C").End(xlUp).Row

    ' Recorre TEMPOREROS
    For i = 2 To ultFilaTemp
        
        dni = Trim(wsTemp.Cells(i, "B").Value)
        
        ' Busca el DNI en COMPARACIONES
        For r = 2 To ultFilaComp
            
            If Trim(wsComp.Cells(r, "C").Value) = dni Then
                
                ' Si columna N está vacía
                If wsTemp.Cells(i, "N").Value = "" Then
                    
                    ' Copia COMPARACIONES columna E ? TEMPOREROS columna N
                    wsTemp.Cells(i, "N").Value = wsComp.Cells(r, "E").Value
                    
                End If
                
                Exit For ' deja de buscar, ya encontró el DNI
            End If
            
        Next r
        
    Next i

    MsgBox "Proceso completado.", vbInformation

End Sub

