'===============================================================
'   MÓDULO THISWORKBOOK
'   Gestión completa de validaciones, colores y avisos
'===============================================================


'***************************************************************
' EVENTO: Workbook_SheetChange
' Se ejecuta cada vez que se modifica cualquier celda del libro
'***************************************************************
Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)

    '-----------------------------------------------------------
    ' PROTECCIÓN BÁSICA
    '-----------------------------------------------------------
    On Error GoTo Salir
    Application.EnableEvents = False


    '-----------------------------------------------------------
    ' NO EJECUTAR NADA EN LA HOJA "COMPARACIONES"
    '-----------------------------------------------------------
    Select Case UCase(Sh.Name)
    Case "COMPARACIONES", "BAJAS DEFINITIVAS"
        GoTo Salir
    End Select



    '-----------------------------------------------------------
    ' 0. VALIDACIÓN Y CORRECCIÓN DE DNI / NIE (COLUMNA B)
    '-----------------------------------------------------------
    If Not Intersect(Target, Sh.Columns("B")) Is Nothing Then
        If Target.CountLarge = 1 Then

            Dim txt As String
            txt = UCase(Trim(Target.Value))

            Dim letras As String
            letras = "TRWAGMYFPDXBNJZSQVHLCKE"

            Dim numero As String
            Dim resto As Integer
            Dim letraCorrecta As String
            Dim letraEscrita As String

            '--- DNI sin letra
            If txt Like "########" Then
                numero = txt
                resto = CLng(numero) Mod 23
                letraCorrecta = Mid(letras, resto + 1, 1)
                Target.Value = numero & letraCorrecta
                GoTo Continuar
            End If

            '--- DNI con letra
            If txt Like "########?" Then
                numero = Left(txt, 8)
                letraEscrita = Right(txt, 1)
                resto = CLng(numero) Mod 23
                letraCorrecta = Mid(letras, resto + 1, 1)
                If letraCorrecta <> letraEscrita Then
                    Target.Value = numero & letraCorrecta
                End If
                GoTo Continuar
            End If

            '--- NIE sin letra
            If txt Like "[XYZ]#######" Then
                Select Case Left(txt, 1)
                    Case "X": numero = "0" & Mid(txt, 2)
                    Case "Y": numero = "1" & Mid(txt, 2)
                    Case "Z": numero = "2" & Mid(txt, 2)
                End Select
                resto = CLng(numero) Mod 23
                letraCorrecta = Mid(letras, resto + 1, 1)
                Target.Value = txt & letraCorrecta
                GoTo Continuar
            End If

            '--- NIE con letra
            If txt Like "[XYZ]#######?" Then
                Dim base As String
                base = Left(txt, 8)
                letraEscrita = Right(txt, 1)
                Select Case Left(base, 1)
                    Case "X": numero = "0" & Mid(base, 2)
                    Case "Y": numero = "1" & Mid(base, 2)
                    Case "Z": numero = "2" & Mid(base, 2)
                End Select
                resto = CLng(numero) Mod 23
                letraCorrecta = Mid(letras, resto + 1, 1)
                If letraCorrecta <> letraEscrita Then
                    Target.Value = base & letraCorrecta
                End If
                GoTo Continuar
            End If

        End If
    End If

Continuar:


    '-----------------------------------------------------------
    ' 1. DETECCIÓN DE DUPLICADOS EN COLUMNA B (TODAS LAS HOJAS)
    '-----------------------------------------------------------
    If Not Intersect(Target, Sh.Columns("B")) Is Nothing Then
        If Target.CountLarge = 1 Then

            Dim valor As String
            valor = Trim(Target.Value)

            If valor <> "" Then
                Dim ws As Worksheet
                Dim r As Range

                For Each ws In ThisWorkbook.Worksheets
                    If UCase(ws.Name) <> "COMPARACIONES" Then
                        Set r = ws.Columns("B").Find(What:=valor, LookAt:=xlWhole)
                        If Not r Is Nothing Then
                            If Not (ws.Name = Sh.Name And r.Row = Target.Row) Then
                                MsgBox "? EL VALOR '" & valor & "' YA EXISTE." & vbCrLf & _
                                       "Hoja: " & ws.Name & " (Fila " & r.Row & ")", _
                                       vbCritical, "DUPLICADO"
                                Target.ClearContents
                                GoTo Salir
                            End If
                        End If
                    End If
                Next ws
            End If
        End If
    End If


    '-----------------------------------------------------------
    ' 2. CLASIFICAR NACIONALIDAD (FUNCIÓN EXTERNA)
    '-----------------------------------------------------------
    Call ClasificarNacionalidad_ExcluyendoComparaciones


    '-----------------------------------------------------------
    ' 3. VALIDAR MAYORÍA DE EDAD (COLUMNA C)
    '-----------------------------------------------------------
    If Not Intersect(Target, Sh.Columns("C")) Is Nothing Then
        If Target.CountLarge = 1 And Target.Row >= 2 Then
            If IsDate(Target.Value) Then
                If CDate(Target.Value) > DateAdd("yyyy", -18, Date) Then
                    MsgBox "? El trabajador no es mayor de edad.", vbCritical
                    Target.ClearContents
                    GoTo Salir
                End If
            End If
        End If
    End If


    '-----------------------------------------------------------
    ' 4. VALIDACIÓN FECHAS ALTA (F) Y BAJA (G)
    '-----------------------------------------------------------
    If Not Intersect(Target, Sh.Columns("G")) Is Nothing Then
        If IsDate(Target.Value) And IsDate(Sh.Cells(Target.Row, "F").Value) Then
            If Target.Value < Sh.Cells(Target.Row, "F").Value Then
                MsgBox "? La fecha de baja no puede ser anterior a la de alta.", vbCritical
                Target.ClearContents
                GoTo Salir
            End If
        End If
    End If

    If Not Intersect(Target, Sh.Columns("F")) Is Nothing Then
        If IsDate(Target.Value) And IsDate(Sh.Cells(Target.Row, "G").Value) Then
            If Sh.Cells(Target.Row, "G").Value < Target.Value Then
                MsgBox "? La fecha de baja es anterior a la nueva fecha de alta.", vbCritical
                Sh.Cells(Target.Row, "G").ClearContents
                GoTo Salir
            End If
        End If
    End If


    '-----------------------------------------------------------
    ' 5. COLORES DE FILA SEGÚN ESTADO EN COLUMNA G
    '    PRIORIDAD:
    '    1º BAJA MEDICA (verde)
    '    2º COLORES POR FECHA (EvaluarFechaEnFila)
    '-----------------------------------------------------------
    If Not Intersect(Target, Sh.Columns("G")) Is Nothing Then
        If Target.CountLarge = 1 And Target.Row >= 2 Then
            Call EvaluarEstadoFila(Sh, Target.Row)
        End If
    End If


    '===========================================================
    ' ?? AQUÍ PUEDES AÑADIR NUEVAS FUNCIONES FUTURAS
    '    (antes de Salir para respetar EnableEvents)
    '===========================================================


Salir:
    ' Reactivar eventos SIEMPRE
    Application.EnableEvents = True

End Sub


'***************************************************************
' FUNCIÓN: EVALUAR ESTADO DE FILA (COLUMNA G)
'***************************************************************
Private Sub EvaluarEstadoFila(ByVal Sh As Worksheet, ByVal fila As Long)

    Dim texto As String
    texto = UCase(Trim(Sh.Cells(fila, "G").Value))

    '--- PRIORIDAD ABSOLUTA: BAJA MEDICA
    If InStr(texto, "BAJA MEDICA") > 0 Then

        ' Color verde #00B050
        Sh.Rows(fila).Font.Color = RGB(0, 176, 80)

    Else
        ' Si NO hay BAJA MEDICA ? aplicar lógica normal por fecha
        Call EvaluarFechaEnFila(Sh, fila)
    End If

End Sub


'***************************************************************
' FUNCIÓN AUXILIAR: COMPROBAR EXCLUSIONES
'***************************************************************
Private Function EstaExcluido(valor As String, lista As Variant) As Boolean

    Dim elem As Variant
    For Each elem In lista
        If UCase(Trim(valor)) = UCase(Trim(elem)) Then
            EstaExcluido = True
            Exit Function
        End If
    Next elem

    EstaExcluido = False

End Function


'***************************************************************
' EVENTO: Workbook_Open
' Avisos de vencimientos y cumpleaños
'***************************************************************
Private Sub Workbook_Open()

    Dim ws As Worksheet
    Dim ultimaFila As Long
    Dim i As Long
    Dim hoy As Date
    Dim diasAviso As Long

    hoy = Date
    diasAviso = 30

    Dim msg As String
    msg = ""

    For Each ws In ThisWorkbook.Worksheets
    
         Select Case UCase(ws.Name)
            Case "COMPARACIONES", "BAJAS DEFINITIVAS"
                GoTo SiguienteHojaOpen
        End Select

            ultimaFila = ws.Cells(ws.Rows.count, "A").End(xlUp).Row

            For i = 2 To ultimaFila

                '--- Reconocimientos medicos (col N)
                If IsDate(ws.Cells(i, "N").Value) Then
                    If ws.Cells(i, "N").Value < hoy Then
                        msg = msg & vbCrLf & "VENCIDO: " & ws.Cells(i, "A").Value & _
                              " (" & ws.Name & ")"
                    End If
                End If

                '--- Cumpleaños (col C)
                If IsDate(ws.Cells(i, "C").Value) Then
                    If Day(ws.Cells(i, "C").Value) = Day(hoy) And _
                       Month(ws.Cells(i, "C").Value) = Month(hoy) Then
                        msg = msg & vbCrLf & " * Cumpleaños: " & ws.Cells(i, "A").Value & _
                              " (" & ws.Name & ")"
                    End If
                End If

            Next i
        
SiguienteHojaOpen:

    Next ws

    If msg <> "" Then
        MsgBox "ALERTAS DEL DÍA:" & vbCrLf & msg, vbInformation
    End If

End Sub


'======================== FIN DEL MÓDULO =======================




