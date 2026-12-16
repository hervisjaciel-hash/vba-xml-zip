Attribute VB_Name = "ComprimirArchivo"
'==================================================================================================================
'Proyecto:       vba-xml-zip
'Módulo:         ComprimirArchivo
'Descripción:    Comprime archivos en la ruta especificada a .zip
'Autor:          Jaciel Jorge Hervis Gil
'Versión:        2.1.0
'Fecha:          10/12/2026
'Copyright:      (c) 2026 Jaciel Hervis. Todos los derechos reservados
'==================================================================================================================



Option Explicit

Sub ComprimeArchivos()
    Dim rutaArchivo As String
    Dim rutaZip As String
    Dim comando As String
    Dim shell As Object
    Dim resultado As Long
    Dim NombreArchivo As String
    
    On Error GoTo etiqueta
    
    'Declarar las rutas de los archivos para su confeccion
    NombreArchivo = Hoja2.Range("C18").Value
    rutaArchivo = ThisWorkbook.Path & "\ArchivosXML"
    rutaZip = ThisWorkbook.Path & "\ArchivosZIP\" & Hoja2.Range("C19").Value
    comando = "cmd /c tar -a -c -f " & VBA.Chr(34) & rutaZip & VBA.Chr(34) & " -C " & VBA.Chr(34) & rutaArchivo & VBA.Chr(34) & " " & VBA.Chr(34) & NombreArchivo & VBA.Chr(34)
    
    'Eliminar los archivos zip por si existen
    If VBA.Dir(rutaZip) <> "" Then
        Kill rutaZip
    End If
    
    'Crear el objeto Shell para trabajar con comandos CMD
    Set shell = CreateObject("WScript.Shell")
    
    'Controlar que la tabla no tenga filas en blanco para proceder a comprimir los archivos
    If Hoja2.Range("C19").Value <> "" Then
        resultado = shell.Run(comando, 0, True)
    Else
        MsgBox "La tabla no puede tener filas en blanco", vbCritical, "ALERTA"
    End If
   
    'Validar si hay errores en el proceso de conpreción del archivo
    If resultado = 0 Then
        MsgBox "Archivo comprimido correctamente", vbInformation
    Else
        MsgBox "Error al comprimir archivo. Codigo de salida:" & resultado, vbCritical
    End If
    
    Exit Sub
    
etiqueta:
    MsgBox "Ha ocurrido un error al comprimir el archivo. Error descripcion:" & VBA.Err.Description & ". Por favor verifique los nombres de los archivos y las rutas de acceso", vbCritical, "ALERTA"
    


End Sub
