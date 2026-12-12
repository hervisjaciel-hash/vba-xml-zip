VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'Proyecto:       vba-xml-zip
'Descripción:    Crea las carpetas donde se van a crear todos los archivos los xml, zip, bat y txt
'Autor:          Jaciel Jorge Hervis Gil
'Versión:        2.0.0
'Fecha:          10/12/2026
'Copyright:      (c) 2026 Jaciel Hervis. Todos los derechos reservados
'Licencia:       Propietaria - Todos los derechos reservados
'======================================================================================================


Private Sub Workbook_Open()
'    Dim objCreaCarpetas As FileSystemObject
'    Dim objCreaArchivoTXT As TextStream
    
    Dim objCreaCarpetas As Object
    Dim objCreaArchivoTXT As Object
    
    Dim strRutaCarpetaXML As String
    Dim strRutaCarpetaZIP As String
    Dim strRutaCarpetaBakup As String
    Dim strRutaArchivoTXT As String
    Dim strRutaCarpetaBackupModelo As String
    
    'Rutas para crear las carpetas para almacenar los datos de los archivos
    
    strRutaCarpetaXML = ThisWorkbook.Path & Application.PathSeparator & "ArchivosXML"
    strRutaCarpetaZIP = ThisWorkbook.Path & Application.PathSeparator & "ArchivosZIP"
    strRutaCarpetaBakup = ThisWorkbook.Path & Application.PathSeparator & "Backups"
    strRutaArchivoTXT = ThisWorkbook.Path & Application.PathSeparator & "ArchivosZIP\" & "Comentario.txt"
    strRutaCarpetaBackupModelo = ""
    
    
'    Set objCreaCarpetas = New FileSystemObject
    Set objCreaCarpetas = CreateObject("Scripting.FileSystemObject")
    
    'Aqui se confirma si los archivos no estan creados y en el caso de no crearlos se crean
    
    'Carpeta donde se guardan los archivos xml
    If objCreaCarpetas.FolderExists(strRutaCarpetaXML) = False Then
        objCreaCarpetas.CreateFolder (strRutaCarpetaXML)
        MsgBox "Se ha creado la carpeta " & "ArchivosXML", vbInformation
    End If
    
    'Carpeta donde se guardan los archivos comprimidos a .zip
    If objCreaCarpetas.FolderExists(strRutaCarpetaZIP) = False Then
        objCreaCarpetas.CreateFolder (strRutaCarpetaZIP)
        MsgBox "Se ha creado la carpeta " & "ArchivosZIP", vbInformation
    End If
    
    'Carpeta donde se guarda la copia de seguridad o los Backups
    If objCreaCarpetas.FolderExists(strRutaCarpetaBakup) = False Then
        objCreaCarpetas.CreateFolder (strRutaCarpetaBakup)
        MsgBox "Se ha creado la carpeta " & "Backups", vbInformation
    End If
    
    'Esta crea el archivo del comentario que va en la carpeta de los Zip
    If objCreaCarpetas.FileExists(strRutaArchivoTXT) = False Then
        Set objCreaArchivoTXT = objCreaCarpetas.CreateTextFile(strRutaArchivoTXT, True)
        With objCreaArchivoTXT
            .WriteLine "SIGELITE 1.1"
        End With
        MsgBox "Se a creado el archivo de texto " & "Comentario.txt", vbInformation
    End If
      Application.Visible = False
      uf_panel_control.Show
      
      Set objCreaArchivoTXT = Nothing
      Set objCreaCarpetas = Nothing
End Sub
