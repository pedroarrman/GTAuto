'---------------------------------------------------------------
' PROCEDIMIENTO: CompararNombres
' OBJETIVO:
'   - Comparar la lista de nombres de una hoja de SOCIEDAD con la hoja COMPARACIONES.
'   - Marcar en azul los nombres que ya existen en COMPARACIONES.
'   - Insertar en rojo los nombres nuevos (que no existen en COMPARACIONES).
'   - Detecta nombres aunque estén en distinto orden y normaliza tildes y guiones.
'   * SE NECESITA AÑADIR UNA LÓGICA QUE ENTIENDA LAS ABREVIATURAS, POR EJEMPLO: fdez. y fernandez COMO UNA MISMA COSA
'---------------------------------------------------------------
Sub CompararNombres()

    '-----------------------------------------------------------
    ' Declaración de variables
    '-----------------------------------------------------------
    Dim wsSOCIEDAD As Worksheet         ' Hoja de la SOCIEDAD (donde están los nombres a comparar)
    Dim wsComparaciones As Worksheet    ' Hoja COMPARACIONES
    Dim dict As Object                  ' Diccionario para almacenar nombres únicos de COMPARACIONES
    Dim i As Long                       ' Contador de bucles
    Dim filaInsertar As Long            ' Fila donde se insertarán nombres nuevos
    Dim nombreOriginal As String        ' Nombre tal como aparece en la hoja
    Dim nombreNormalizado As String     ' Nombre normalizado para comparación
    Dim ultimaFilaSOCIEDAD As Long      ' Última fila con datos en la hoja SOCIEDAD
    Dim ultimaFilaComp As Long          ' Última fila con datos en hoja COMPARACIONES
    Dim columnaNombres As String        ' Columna donde están los nombres en la hoja SOCIEDAD
    Dim columnaComparaciones As String  ' Columna donde están los nombres en hoja COMPARACIONES

    '-----------------------------------------------------------
    ' Asignar hojas
    '-----------------------------------------------------------
    Set wsSOCIEDAD = ThisWorkbook.Sheets("TEMPOREROS") ' Cambiar al nombre de la hoja SOCIEDAD correspondiente
    Set wsComparaciones = ThisWorkbook.Sheets("COMPARACIONES")

    '-----------------------------------------------------------
    ' Definir columnas de nombres
    '-----------------------------------------------------------
    columnaNombres = "A"           ' Columna de nombres en hoja SOCIEDAD
    columnaComparaciones = "A"     ' Columna de nombres en hoja COMPARACIONES

    '-----------------------------------------------------------
    ' Crear diccionario para búsqueda rápida de nombres
    '-----------------------------------------------------------
    Set dict = CreateObject("Scripting.Dictionary")

    '-----------------------------------------------------------
    ' Obtener la última fila con datos en ambas hojas
    '-----------------------------------------------------------
    ultimaFilaComp = wsComparaciones.Cells(wsComparaciones.Rows.count, columnaComparaciones).End(xlUp).Row
    ultimaFilaSOCIEDAD = wsSOCIEDAD.Cells(wsSOCIEDAD.Rows.count, columnaNombres).End(xlUp).Row

    '-----------------------------------------------------------
    ' Llenar el diccionario con nombres de la hoja COMPARACIONES
    ' Normalización robusta: insensible a mayúsculas, tildes, guiones y orden de palabras
    '-----------------------------------------------------------
    For i = 1 To ultimaFilaComp
        nombreOriginal = Trim(wsComparaciones.Cells(i, columnaComparaciones).Value)
        If Len(nombreOriginal) > 0 Then
            nombreNormalizado = NormalizarNombre(nombreOriginal)
            If Not dict.exists(nombreNormalizado) Then
                dict.Add nombreNormalizado, nombreOriginal
            End If
        End If
    Next i

    '-----------------------------------------------------------
    ' Comparar nombres de la hoja SOCIEDAD con COMPARACIONES
    '-----------------------------------------------------------
    For i = 1 To ultimaFilaSOCIEDAD
        nombreOriginal = Trim(wsSOCIEDAD.Cells(i, columnaNombres).Value)
        nombreNormalizado = NormalizarNombre(nombreOriginal)

        If dict.exists(nombreNormalizado) Then
            ' Marcar en azul los nombres que ya existen
            wsSOCIEDAD.Cells(i, columnaNombres).Font.Color = RGB(0, 102, 204)
            dict.Remove nombreNormalizado ' Quitar del diccionario para dejar solo los nombres no encontrados
        End If
    Next i

    '-----------------------------------------------------------
    ' Insertar los nombres que NO se encontraron en la hoja SOCIEDAD
    '-----------------------------------------------------------
    filaInsertar = ultimaFilaSOCIEDAD + 1
    Dim clave As Variant
    For Each clave In dict.Keys
        wsSOCIEDAD.Cells(filaInsertar, columnaNombres).Value = dict(clave) ' Insertar nombre original
        wsSOCIEDAD.Cells(filaInsertar, columnaNombres).Interior.Color = RGB(255, 0, 0) ' Pintar de rojo
        filaInsertar = filaInsertar + 1
    Next clave

    '-----------------------------------------------------------
    ' Mensaje final al usuario
    '-----------------------------------------------------------
    MsgBox "Proceso completado. Nombres duplicados marcados en azul y nombres nuevos en rojo.", vbInformation

End Sub

'---------------------------------------------------------------
' FUNCIÓN: NormalizarNombre
' OBJETIVO:
'   - Normalizar nombres para comparación robusta.
'   - Insensible a mayúsculas/minúsculas, tildes, guiones y orden de palabras.
'---------------------------------------------------------------
Function NormalizarNombre(nombre As String) As String
    Dim palabras() As String
    Dim lista() As String
    Dim i As Long, j As Long
    Dim temp As String
    Dim count As Long

    '-----------------------------------------------------------
    ' Convertir a minúsculas y eliminar espacios al inicio y fin
    '-----------------------------------------------------------
    nombre = Trim(LCase(nombre))

    '-----------------------------------------------------------
    ' Reemplazar caracteres con tilde por su equivalente sin tilde
    ' Reemplazar ñ por n y guiones por espacios
    '-----------------------------------------------------------
    nombre = Replace(nombre, "á", "a")
    nombre = Replace(nombre, "é", "e")
    nombre = Replace(nombre, "í", "i")
    nombre = Replace(nombre, "ó", "o")
    nombre = Replace(nombre, "ú", "u")
    nombre = Replace(nombre, "ü", "u")
    nombre = Replace(nombre, "ñ", "n")
    nombre = Replace(nombre, "-", " ")

    '-----------------------------------------------------------
    ' Separar en palabras y limpiar palabras vacías
    '-----------------------------------------------------------
    palabras = Split(nombre, " ")
    ReDim lista(0)
    count = 0
    For i = LBound(palabras) To UBound(palabras)
        If Trim(palabras(i)) <> "" Then
            ReDim Preserve lista(count)
            lista(count) = Trim(palabras(i))
            count = count + 1
        End If
    Next i

    '-----------------------------------------------------------
    ' Ordenar palabras alfabéticamente (burbuja simple)
    '-----------------------------------------------------------
    For i = LBound(lista) To UBound(lista) - 1
        For j = i + 1 To UBound(lista)
            If lista(j) < lista(i) Then
                temp = lista(i)
                lista(i) = lista(j)
                lista(j) = temp
            End If
        Next j
    Next i

    '-----------------------------------------------------------
    ' Unir palabras nuevamente en un solo string normalizado
    '-----------------------------------------------------------
    NormalizarNombre = Join(lista, " ")
End Function

