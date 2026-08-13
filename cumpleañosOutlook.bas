Option Explicit
' ================================================================
'      AUTOMATIZACIÓN DE FELICITACIONES DE CUMPLEAÑOS
'      Adaptada al Excel real del Grupo Escribano
' ================================================================
' - Lee un Excel con 9 hojas (usa solo 7)
' - Columnas relevantes:
'       A  → Nombre completo
'       C  → Fecha de nacimiento
'       Q  → Email
' - Envia felicitación solo el día exacto
' - Evita duplicados mediante archivo log
' - Usa la copia LOCAL del Excel (más estable)
' - Firma corporativa incluida
' - Cierre garantizado de Excel (evita bloqueos)
' ================================================================



' ================================================================
'   MACRO PRINCIPAL
' ================================================================
Sub EnviarFelicitacionesCumpleanos()

    ' Objetos Excel
    Dim xlApp As Object
    Dim xlBook As Object
    Dim xlSheet As Object

    Dim ultimaFila As Long
    Dim fila As Long

    ' Datos por empleado
    Dim email As String
    Dim nombre As String
    Dim fechaNacimiento As Date

    Dim hoyDiaMes As String
    Dim cumpleDiaMes As String

    ' Ruta de la copia local (la buena)
    Dim rutaExcel As String
    rutaExcel = "C:\Users\pedro\Documents\base de datos trabajadores internos GRUPO ESCRIBANO (En Local).xlsm"

    ' Archivo log para evitar duplicados diarios
    Dim logPath As String
    logPath = "C:\Users\pedro\Documents\cumpleanos_enviados.txt"

    hoyDiaMes = Format(Date, "dd/mm")

    ' Crear FSO
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Crear log si no existe
    If Not fso.FileExists(logPath) Then
        Dim lf As Object
        Set lf = fso.CreateTextFile(logPath, True)
        lf.Close
    End If

    ' ================================================================
    ' ABRIR EXCEL SIN MOSTRARLO (modo seguro y silencioso)
    ' ================================================================
    On Error GoTo cerrarExcelSeguro

    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = False
    xlApp.DisplayAlerts = False

    Set xlBook = xlApp.Workbooks.Open(rutaExcel)

    ' ================================================================
    '  LISTA DE HOJAS QUE SÍ DEBEMOS LEER
    ' ================================================================
    Dim hojasValidas As Variant
    hojasValidas = Array( _
        "ESCRIBANO CABAÑERO", _
        "UTE DESAFIHO", _
        "MOJORNE", _
        "TERRERO", _
        "TEULADA", _
        "ALBAGRARIA", _
        "TEMPOREROS" _
    )

    Dim h As Variant

    ' ================================================================
    '   RECORRER TODAS LAS HOJAS VÁLIDAS
    ' ================================================================
    For Each h In hojasValidas

        ' Comprobar que la hoja exista
        On Error Resume Next
        Set xlSheet = xlBook.Worksheets(h)
        If Err.Number <> 0 Then
            Err.Clear
            On Error GoTo cerrarExcelSeguro
            GoTo siguienteHoja
        End If
        On Error GoTo cerrarExcelSeguro

        ' Última fila de la hoja (columna A)
        ultimaFila = xlSheet.Cells(xlSheet.Rows.Count, 1).End(-4162).Row

        ' ================================================================
        '   LEER FILA A FILA
        ' ================================================================
        For fila = 2 To ultimaFila

            email = Trim(xlSheet.Cells(fila, 17).Value)   ' Columna Q = 17
            nombre = Trim(xlSheet.Cells(fila, 1).Value)  ' Columna A
            fechaNacimiento = xlSheet.Cells(fila, 3).Value ' Columna C

            ' → Ignorar filas sin email
            If email <> "" Then

                ' Validar fecha
                If IsDate(fechaNacimiento) Then

                    cumpleDiaMes = Format(fechaNacimiento, "dd/mm")

                    ' Comprobar si es hoy y no está enviado aún
                    If cumpleDiaMes = hoyDiaMes And Not YaEnviado(email, logPath) Then
                        Call EnviarMail(email, nombre)
                        Call RegistrarEnvio(email, logPath)
                    End If

                End If
            End If

        Next fila

siguienteHoja:
    Next h


cerrarExcelSeguro:

    ' ================================================================
    '   CERRAR EXCEL DE FORMA SEGURA
    ' ================================================================
    On Error Resume Next
    If Not xlBook Is Nothing Then xlBook.Close False
    If Not xlApp Is Nothing Then xlApp.Quit

    Set xlSheet = Nothing
    Set xlBook = Nothing
    Set xlApp = Nothing

End Sub



' ================================================================
'   ENVÍO DEL CORREO ELECTRÓNICO
' ================================================================
Sub EnviarMail(destinatario As String, nombre As String)

    Dim mail As Outlook.MailItem
    Set mail = Application.CreateItem(olMailItem)

    mail.To = destinatario
    mail.Subject = "Felicitación de cumpleaños"

    ' ================================================================
    '   CUERPO HTML DEL MENSAJE (CLÁSICO + PROFESIONAL)
    ' ================================================================
    mail.HTMLBody = _
    "<div style='font-family:Calibri,Arial,sans-serif; font-size:11pt; color:#000000;'>" & _
        "<p>Estimado/a " & nombre & ",</p>" & _
        "<p>Desde <strong>Escribano Cabañero, S.L.</strong> le hacemos llegar nuestros mejores deseos en el día de su cumpleaños.</p>" & _
        "<p>Esperamos que disfrute de una excelente jornada.</p>" & _
        "<p>Reciba un cordial saludo.</p>" & _
        "<br>" & _
        "<div style='font-size:11pt;'>" & _
            "<p><img src='https://escribanosl.es/wp-content/uploads/2022/05/logo_web.png' " & _
            "alt='Escribano Cabañero, S.L.' style='max-width:180px; height:auto;'></p>" & _
            "<p>C/ Terrero 61 Apto 240<br>02630 La Roda (Albacete)</p>" & _
            "<p><strong><a href='https://www.linkedin.com/in/pedro-arribas-manzano-616759a5/?utm_source=share&utm_campaign=share_via&utm_content=profile&utm_medium=android_app' " & _
            "style='color:#000000; text-decoration:none;'>Pedro Arribas Manzano</a></strong><br>Departamento de RR.HH</p>" & _
            "<p>Tel. <a href='https://wa.me/609829734' style='color:#000000; text-decoration:none;'>609 829 734</a><br>" & _
            "<a href='mailto:rrhh@escribanosl.es'>rrhh@escribanosl.es</a></p>" & _
            "<hr style='border:none; border-top:1px solid #999999;'>" & _
            "<p style='font-size:9pt; color:#555555;'><strong>CONFIDENCIALIDAD:</strong> Este correo electrónico y cualquier fichero anexo puede contener información confidencial dirigida exclusivamente a su(s) destinatario(s).</p>" & _
            "<p style='font-size:9pt; color:#555555;'>ESCRIBANO CABAÑERO, S.L. trata sus datos personales conforme a la normativa vigente. Puede ejercer sus derechos enviando email a <a href='mailto:rrhh@escribanosl.es'>rrhh@escribanosl.es</a> o presentar reclamación ante <a href='https://www.aepd.es'>www.aepd.es</a>.</p>" & _
            "<p style='font-size:9pt; color:#777777; font-style:italic;'>Antes de imprimir este e-mail piense bien si es necesario hacerlo.</p>" & _
        "</div>" & _
    "</div>"

    mail.Send

End Sub



' ================================================================
'   COMPROBAR SI YA SE ENVIÓ HOY
' ================================================================
Function YaEnviado(email As String, logPath As String) As Boolean

    Dim fso As Object
    Dim logFile As Object
    Dim linea As String
    Dim datos() As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set logFile = fso.OpenTextFile(logPath, 1)

    YaEnviado = False

    Do While Not logFile.AtEndOfStream
        linea = logFile.ReadLine
        datos = Split(linea, ";")
        If UBound(datos) >= 1 Then
            If Trim(datos(0)) = email And Trim(datos(1)) = Format(Date, "yyyy-mm-dd") Then
                YaEnviado = True
                Exit Do
            End If
        End If
    Loop

    logFile.Close

End Function



' ================================================================
'   REGISTRAR ENVÍO EN ARCHIVO LOG
' ================================================================
Sub RegistrarEnvio(email As String, logPath As String)

    Dim fso As Object
    Dim logFile As Object

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set logFile = fso.OpenTextFile(logPath, 8, True)

    logFile.WriteLine email & ";" & Format(Date, "yyyy-mm-dd")
    logFile.Close

End Sub



' ================================================================
'   EJECUCIÓN AUTOMÁTICA AL INICIAR OUTLOOK
' ================================================================
Private Sub Application_Startup()
    Call EnviarFelicitacionesCumpleanos
End Sub
