# Anotaciones
Utiliza este repositorio para guardar notas de programación.

## Notas VBA
### Abrir archivos de Excel
~~~
' Macro para pedirle al usuario que elija el archivo a utilizar

Sub AbrirArchivoSeleccionado()
    Dim xFilePath As String
    Dim xObjFD As FileDialog
    
    Set xObjFD = Application.FileDialog(msoFileDialogFilePicker)
    With xObjFD
        .AllowMultiSelect = False
        .Filters.Add "Excel Files", "*.xls; *.xlsx; *.xlsm; *.xlsb", 1
        .Show
        If .SelectedItems.Count > 0 Then
            xFilePath = .SelectedItems.Item(1)
            Workbooks.Open xFilePath
        End If
    End With
End Sub   
~~~
