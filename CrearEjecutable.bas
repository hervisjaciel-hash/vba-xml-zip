Attribute VB_Name = "CrearEjecutable"
'==================================================================================================================
'Proyecto:       vba-xml-zip
'Módulo:         CrearEjecutable
'Descripción:    Crea el archivo ejecutable que pone el comentario al archivo .zip mediante WinRAR
'Autor:          Jaciel Jorge Hervis Gil
'Versión:        2.1.0
'Fecha:          10/12/2026
'Copyright:      (c) 2026 Jaciel Hervis. Todos los derechos reservados
'==================================================================================================================

Option Explicit


Sub CreaArchivoEjecutable()
    Dim strRutaArchivoZIP As String
'    Dim objarchivo As FileSystemObject
'    Dim strArchivo As TextStream
    
    Dim objarchivo As Object
    Dim strArchivo As Object
    Dim strRutaComentario As String
    Dim strRutaArchivoEjecutable As String
    
    On Error GoTo etiqueta
    
    
    'Rutas para los archivos .zip, .bat, .txt correspondientes a archivo comprimido, archivo por lotes para poner el comentario y comentario para poner al archivo comprimido
    
    strRutaArchivoZIP = ThisWorkbook.Path & "\ArchivosZIP\" & Hoja2.Range("C19").Value
    strRutaArchivoEjecutable = ThisWorkbook.Path & "\" & "Coment" & " " & Hoja2.Range("C5").Value & ".bat"
    strRutaComentario = ThisWorkbook.Path & "\ArchivosZIP\Comentario.txt"
    
    'Declaramos la variable tipo objeto para crear y modificar archivos
    
'    Set objarchivo = New FileSystemObject
    
    Set objarchivo = CreateObject("Scripting.FileSystemObject")
    Set strArchivo = objarchivo.CreateTextFile(strRutaArchivoEjecutable, True)
    
    
    'Escrivimos el archivo ejecutable (.bat)
    
    With strArchivo
        .WriteLine "@echo off"
        .WriteLine VBA.Chr(34) & "C:\Archivos de programa\WinRAR\WinRAR.exe" & VBA.Chr(34) & " c -z" & VBA.Chr(34) & strRutaComentario & VBA.Chr(34) & " " & VBA.Chr(34) & strRutaArchivoZIP & VBA.Chr(34)
        .WriteLine "exit /b %ERRORLEVEL%"
        .Close
    End With
    
    'Controlamos queexista el nombre del archivo XML
    
    If Hoja2.Range("C18").Value <> VBA.Constants.vbNullString Then
        VBA.shell strRutaArchivoEjecutable, vbHide
    Else
        MsgBox "No pueden existir valores en blanco en la tabla por favor verifique.", vbInformation
    End If
   
    MsgBox "Se a puesto el comentario al archivo " & Hoja2.Range("C19").Value & " en la ruta: " & strRutaArchivoZIP & " con exito.", vbInformation
   
   'Eliminamos el archivo ejecutable para mejor seguridad.
   
   If VBA.Dir(strRutaArchivoEjecutable) <> "" Then
        Kill strRutaArchivoEjecutable
    End If
   
   Exit Sub
   
   
etiqueta:
   MsgBox "A ocurrido el error " & VBA.Err.Description & " Verifique los nombres y las rutas de los archivos.", vbCritical, "ALERTA"
   
   
   
    Set strArchivo = Nothing
    Set objarchivo = Nothing
End Sub
