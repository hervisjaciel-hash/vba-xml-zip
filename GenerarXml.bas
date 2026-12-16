Attribute VB_Name = "GenerarXml"
'==================================================================================================================
'Proyecto:       vba-xml-zip
'Módulo:         GenerarXML
'Descripción:    Crea archivos xml por medio del objeto FileSystemObject
'Autor:          Jaciel Jorge Hervis Gil
'Versión:        2.1.0
'Fecha:          10/12/2026
'Copyright:      (c) 2026 Jaciel Hervis. Todos los derechos reservados
'Licencia:
'Contacto:       hervisgil@gmail.com
'==================================================================================================================

'Historial:
'   2.0.0 (11/12/2026)
'   1.0.0 (10/12/2026)


Option Explicit

Public Const APP_VERSION As String = "2.1.0"
Public Const APP_AUTOR As String = "Jaciel Jorge Hervis Gil"

Sub CreaArchivosXML()
    Dim strRutaArchivoXML As String
    'Dim objCarpeta As FileSystemObject
    'Dim objarchivo As TextStream
    
    Dim objCarpeta As Object
    Dim objarchivo As Object
    Dim StrNameModelo As String
    Dim strNombreModelo As String
    
    On Error GoTo etiqueta
    
    strNombreModelo = "F" & Hoja2.Cells(6, 3).Value & Hoja2.Cells(7, 3).Value & "_" & Hoja2.Cells(8, 3).Value & "_" & Hoja2.Cells(9, 3).Value & "_" & Hoja2.Cells(10, 3).Value & ".xml"
    StrNameModelo = Hoja2.Cells(6, 3).Value
    strRutaArchivoXML = ThisWorkbook.Path & Application.PathSeparator & "ArchivosXML" & Application.PathSeparator & strNombreModelo

'    Set objCarpeta = New FileSystemObject
    
    'Se crea si no existe o se sobreescribe el archivo .xml
    Set objCarpeta = CreateObject("Scripting.FileSystemObject")
    
    If objCarpeta.FileExists(strRutaArchivoXML) = True Then
        MsgBox "Se va a sobreescribir el archivo con nombre: " & strNombreModelo, vbInformation
        Set objarchivo = objCarpeta.CreateTextFile(strRutaArchivoXML, True)
    Else
        MsgBox "Se va a crear y generar el archivo con nombre: " & strNombreModelo, vbInformation
        Set objarchivo = objCarpeta.CreateTextFile(strRutaArchivoXML, True)
    End If
    
    'Se escribe en el archivo .xml los datos correspondientes al modelo que se elija
    
    With objarchivo
        .WriteLine "<?xml version=" & VBA.Chr(34) & "1.0" & VBA.Chr(34) & "?>"
        .WriteLine "<" & Hoja2.Cells(5, 3).Value & ">"
        
        'Aqui empieza el encabezado del documento
        .WriteLine "  " & "<encabezado>"
        .WriteLine "  " & "  " & "<" & Hoja2.Cells(6, 2).Value & ">" & Hoja2.Cells(6, 3).Value & "</" & Hoja2.Cells(6, 2).Value & ">"
        .WriteLine "  " & "  " & "<" & Hoja2.Cells(7, 2).Value & ">" & Hoja2.Cells(7, 3).Value & "</" & Hoja2.Cells(7, 2).Value & ">"
        .WriteLine "  " & "  " & "<" & Hoja2.Cells(8, 2).Value & ">" & Hoja2.Cells(8, 3).Value & "</" & Hoja2.Cells(8, 2).Value & ">"
        .WriteLine "  " & "  " & "<" & Hoja2.Cells(9, 2).Value & ">" & Hoja2.Cells(9, 3).Value & "</" & Hoja2.Cells(9, 2).Value & ">"
        .WriteLine "  " & "  " & "<" & Hoja2.Cells(10, 2).Value & ">" & Hoja2.Cells(10, 3).Value & "</" & Hoja2.Cells(10, 2).Value & ">"
        .WriteLine "  " & "  " & "<" & Hoja2.Cells(11, 2).Value & ">" & Hoja2.Cells(11, 3).Value & "</" & Hoja2.Cells(11, 2).Value & ">"
        .WriteLine "  " & "  " & "<" & Hoja2.Cells(12, 2).Value & ">" & Hoja2.Cells(12, 3).Value & "</" & Hoja2.Cells(12, 2).Value & ">"
        .WriteLine "  " & "  " & "<observaciones/>"
        .WriteLine "  " & "  " & "<" & Hoja2.Cells(14, 2).Value & ">" & Hoja2.Cells(14, 3).Value & "</" & Hoja2.Cells(14, 2).Value & ">"
        .WriteLine "  " & "</encabezado>"
        
        
        'Contenido o cuerpo del documento
        Dim incrementY As Long
        Dim incrementX As Long
        
        Select Case StrNameModelo
            Case "0758"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 14
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & Hoja7.Cells(incrementY, 3).Value & VBA.Chr(34) & ">"
                    For incrementX = 4 To 12
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja7.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja7.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
                
            Case "0006"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 18
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & Hoja3.Cells(incrementY, 3).Value & VBA.Chr(34) & ">"
                    For incrementX = 4 To 12
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja3.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja3.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
                
            Case "0009"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 26
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & Hoja4.Cells(incrementY, 3).Value & VBA.Chr(34) & ">"
                    For incrementX = 4 To 7
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja4.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja4.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
                
            Case "0336"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 45
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & Hoja5.Cells(incrementY, 3).Value & VBA.Chr(34) & ">"
                    For incrementX = 4 To 11
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja5.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja5.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
            
                Call CreaArchivoTxtBakup(StrNameModelo)
                
            Case "5073"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 29
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & Hoja8.Cells(incrementY, 3).Value & VBA.Chr(34) & ">"
                    For incrementX = 4 To 18
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja8.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja8.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
                
            Case "5202"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 23
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & Hoja9.Cells(incrementY, 3).Value & VBA.Chr(34) & ">"
                    For incrementX = 4 To 7
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja9.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja9.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
                
            Case "0436"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 82
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & Hoja6.Cells(incrementY, 3).Value & VBA.Chr(34) & ">"
                    For incrementX = 4 To 8
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja6.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja6.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
            Case "5924"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 21
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & VBA.CInt(Hoja11.Cells(incrementY, 1).Value) & VBA.Chr(34) & ">"
                    For incrementX = 2 To 4
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja11.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja11.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
                
            Case "5940"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 14
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & VBA.CInt(Hoja16.Cells(incrementY, 1).Value) & VBA.Chr(34) & ">"
                    For incrementX = 2 To 2
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja16.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja16.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
                    
            Case "5927"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 12
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & VBA.CInt(Hoja15.Cells(incrementY, 1).Value) & VBA.Chr(34) & ">"
                    For incrementX = 2 To 4
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja15.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja15.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
            Case "5926"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 25
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & VBA.CInt(Hoja14.Cells(incrementY, 1).Value) & VBA.Chr(34) & ">"
                    For incrementX = 2 To 4
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja14.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja14.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
            Case "5925"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 19
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & VBA.CInt(Hoja13.Cells(incrementY, 1).Value) & VBA.Chr(34) & ">"
                    For incrementX = 2 To 4
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja13.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja13.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
            Case "5921"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 43
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & VBA.CInt(Hoja12.Cells(incrementY, 1).Value) & VBA.Chr(34) & ">"
                    For incrementX = 2 To 4
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja12.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja12.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
            Case "5920"
                .WriteLine "  " & "<paginas>"
                .WriteLine "  " & "  " & "<pagina numpagina=" & VBA.Chr(34) & "1" & VBA.Chr(34) & ">"
                For incrementY = 4 To 154
                    .WriteLine "  " & "  " & "  " & "<indicador codigofila=" & VBA.Chr(34) & VBA.CInt(Hoja10.Cells(incrementY, 1).Value) & VBA.Chr(34) & ">"
                    For incrementX = 2 To 4
                        .WriteLine "  " & "  " & "  " & "  " & "<aspecto alias=" & VBA.Chr(34) & Hoja10.Cells(3, incrementX).Value & VBA.Chr(34) & ">" & VBA.Format(Hoja10.Cells(incrementY, incrementX).Value, "###0.00") & "</aspecto>"
                    Next incrementX
                    .WriteLine "  " & "  " & "  " & "</indicador>"
                Next incrementY
                .WriteLine "  " & "  " & "</pagina>"
                .WriteLine "  " & "</paginas>"
                .WriteLine "</" & Hoja2.Cells(5, 3).Value & ">"
                
                Call CreaArchivoTxtBakup(StrNameModelo)
                
        End Select
    End With
    
    
    MsgBox "Operacion terminada se a creado el archivo con el nombre: " & strNombreModelo, vbInformation
    
    Exit Sub
    
etiqueta:
    MsgBox "Error en la creacion del documento," & VBA.Err.Description, vbInformation
    



    Set objarchivo = Nothing
    Set objCarpeta = Nothing
End Sub


