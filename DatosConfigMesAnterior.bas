Attribute VB_Name = "DatosConfigMesAnterior"
'==================================================================================================================
'Proyecto:       vba-xml-zip
'Módulo:         DatosConfigMesAnterior
'Descripción:    Crea los archivos .txt para guardar los datos como backup y crea una copia del archivo .xlsm
'Autor:          Jaciel Jorge Hervis Gil
'Versión:        2.0.0
'Fecha:          10/12/2026
'Copyright:      (c) 2026 Jaciel Hervis. Todos los derechos reservados
'==================================================================================================================

Option Explicit

Sub CreaArchivoTxtBakup(strNombreHoja As String)

'Dim objFolderBakup As FileSystemObject
'Dim objFileBacup As TextStream

Dim objFolderBackup As Object
Dim objFileBackup As Object
Dim strRutaArchivoBakub As String
Dim incrY As Integer
Dim incrX As Integer
'Dim strNombreHoja As String


strRutaArchivoBakub = ThisWorkbook.Path & Application.PathSeparator & "Backups" & Application.PathSeparator & VBA.Format(VBA.Now, "yyyy-mm-dd-hh-mm-ss") & "-" & Hoja2.Range("C6").Value & ".txt"

'Set objFolderBakup = New FileSystemObject

Set objFolderBackup = CreateObject("Scripting.FileSystemObject")
Set objFileBackup = objFolderBackup.CreateTextFile(strRutaArchivoBakub, True)

'Crea un archivo .txt con la informacion del mes de los modelos, segun cada modelo

With objFileBackup
    Select Case strNombreHoja
        Case "0006"
            For incrY = 3 To 18
                For incrX = 1 To 12
                    If incrX = 12 Then
                        .WriteLine Hoja3.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja3.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
            
        Case "0009"
            For incrY = 3 To 26
                For incrX = 1 To 7
                    If incrX = 7 Then
                        .WriteLine Hoja4.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja4.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
            
        Case "0336"
            For incrY = 3 To 45
                For incrX = 2 To 11
                    If incrX = 11 Then
                        .WriteLine Hoja5.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja5.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
            
        Case "0436"
            For incrY = 3 To 82
                For incrX = 1 To 8
                    If incrX = 8 Then
                        .WriteLine Hoja6.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja6.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
            
        Case "0758"
            For incrY = 3 To 14
                For incrX = 1 To 12
                    If incrX = 12 Then
                        .WriteLine Hoja7.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja7.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
            
        Case "5073"
            For incrY = 3 To 27
                For incrX = 1 To 17
                    If incrX = 17 Then
                        .WriteLine Hoja8.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja8.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
            
        Case "5202"
            For incrY = 3 To 23
                For incrX = 1 To 6
                    If incrX = 6 Then
                        .WriteLine Hoja9.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja9.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
        Case "5920"
            For incrY = 3 To 154
                For incrX = 1 To 4
                    If incrX = 4 Then
                        .WriteLine Hoja10.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja10.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
        Case "5921"
            For incrY = 3 To 43
                For incrX = 1 To 4
                    If incrX = 4 Then
                        .WriteLine Hoja12.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja12.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
        Case "5924"
            For incrY = 3 To 21
                For incrX = 1 To 4
                    If incrX = 4 Then
                        .WriteLine Hoja11.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja11.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
        Case "5925"
            For incrY = 3 To 19
                For incrX = 1 To 4
                    If incrX = 4 Then
                        .WriteLine Hoja13.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja13.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
        Case "5926"
            For incrY = 3 To 25
                For incrX = 1 To 4
                    If incrX = 4 Then
                        .WriteLine Hoja14.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja14.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
        Case "5926"
            For incrY = 3 To 12
                For incrX = 1 To 4
                    If incrX = 4 Then
                        .WriteLine Hoja15.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja15.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
        Case "5926"
            For incrY = 3 To 14
                For incrX = 1 To 2
                    If incrX = 2 Then
                        .WriteLine Hoja16.Cells(incrY, incrX).Value
                    Else
                        .Write Hoja16.Cells(incrY, incrX).Value & ","
                    End If
                Next incrX
            Next incrY
    End Select
End With


Set objFileBackup = Nothing
Set objFolderBackup = Nothing

End Sub

Sub CrearBackupModeloSigeSol()

'Este codigo crea una copia de seguridad o backup del modelo de excel pen caso de que el original sufra algun problema.

    Dim objCarpetaComprobacion As FileSystemObject
    Dim objArchivoComprobacion As TextStream
'    Dim intCantidadArchivos As Integer
    Dim strRutaCarpeta As String
    Dim strRutabackopMes As String
    
    
    strRutabackopMes = ThisWorkbook.Path & Application.PathSeparator & "Backups\" & VBA.Format(VBA.Now, "yyyymmddhhmmss") & ThisWorkbook.Name
    
    Set objCarpetaComprobacion = New FileSystemObject
    
    MsgBox "Se va a realizar una copia de seguridad del Archivo de excel", vbInformation

    ThisWorkbook.SaveCopyAs strRutabackopMes
    
    
    MsgBox "La copia de seguridad del Archivo de excel se ha creado con exitos", vbInformation

    
End Sub
