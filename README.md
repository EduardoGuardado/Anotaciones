# Anotaciones
Utiliza este repositorio para guardar notas de programación.

## Notas VBA
### Acceder a archivos de Excel y copiar su contenido sin abrir el documento
~~~vba
' Macro para pedirle al usuario que elija el archivo a utilizar

Sub CoparDatos()
    Dim xFilePath As String    ' Variable para guardar la ruta del archivo
    Dim xObjFD As FileDialog     ' Variable para ejecutar el cuadro de dialogo para abrir el archivo
    Dim wbDestino As Workbook    ' Variable para guardar el archivo de excel

    ' Le asignamos el objeto de cuadro de dialogo
    Set xObjFD = Application.FileDialog(msoFileDialogFilePicker)

    ' Ejecutamos el bucle para realizar la acción de apertura del archivo
    With xObjFD
        .AllowMultiSelect = False
        .Filters.Add "Excel Files", "*.xls; *.xlsx; *.xlsm; *.xlsb", 1
        .Show
        If .SelectedItems.Count > 0 Then
            xFilePath = .SelectedItems.Item(1)
            Set wbDestino = Workbooks.Open xFilePath                                      ' Abrir el libro externo
            wbDestino.Sheets("Origen").Range("A1:C10").Copy                               ' Copiar datos desde la hoja "Origen" del libro externo
            ThisWorkbook.Sheets("Destino").Range("A1").PasteSpecial xlPasteValues         ' Pegar en el libro actual
            wbDestino.Close SaveChanges:=False                                            ' Cerrar el libro externo sin guardar cambios
        End If
    End With
End Sub
~~~
