VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} uf_panel_control 
   Caption         =   "PANEL DE CONTROL"
   ClientHeight    =   12930
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   14385
   OleObjectBlob   =   "uf_panel_control.frx":0000
   StartUpPosition =   1  'Centrar en propietario
End
Attribute VB_Name = "uf_panel_control"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

'==================================================================================================================
'Proyecto:       vba-xml-zip
'Módulo:         CrearEjecutable
'Descripción:    Crea el archivo ejecutable que pone el comentario al archivo .zip mediante WinRAR
'Autor:          Jaciel Jorge Hervis Gil
'Versión:        2.1.0
'Fecha:          11/12/2026
'Copyright:      (c) 2026 Jaciel Hervis. Todos los derechos reservados
'Licencia:       Propietaria - Todos los derechos reservados
'==================================================================================================================

'Se establesen las variables para las rutas de archivo, libros, hojas,tablas, controles y contadores.
Dim objTblDatos As ListObject
Dim objTblDatosEncavezado As ListObject
Dim strRutaOrigen As Variant
Dim recorrido As Long
Dim control As Object
Dim wbOrigen As Workbook
Dim wsOrigen As Worksheet
Dim wbEsteLibro As Workbook
Dim wsDestino As Worksheet
Dim contador As Long
Dim objPieFormulario As mcCreaPieDeFolmulario


Private Sub UserForm_Initialize()
    Set objTblDatos = Hoja1.ListObjects("tblDatos")
    Set objTblDatosEncavezado = Hoja2.ListObjects("tbl_datos_generales")
    Set wbEsteLibro = ThisWorkbook
    Set objPieFormulario = New mcCreaPieDeFolmulario
    
    'Carga el combo box con los nombres de los modelos
    With Me
        With .cbx_nombre_modelo
            For i = 1 To objTblDatos.ListRows.Count
                .AddItem objTblDatos.DataBodyRange(i, 1).Value
            Next i
        End With
    End With
    
    With objPieFormulario
        .ColorTextoPieDeFolmulario = VBA.ColorConstants.vbBlack
        .FondoPieDeFolmulario = &HE0E0E0
        .LongTopeEtiketa = Me.InsideHeight - 30
        .LongLargoEtiketa = Me.InsideWidth
        .LongAnchoEtiketa = 30
        .LongIzquierdaEtiketa = 0
        .MensajeCaptionEtiketa = VBA.Now
        .CreaPieDeFolmulario uf_panel_control
    End With
End Sub

Private Sub cmb_comprimir_Click()
 'Hace llamado a los modulos que comprimen y crean el ejecotable
    Call ComprimirArchivo.ComprimeArchivos
    Call CrearEjecutable.CreaArchivoEjecutable
End Sub

Private Sub cmb_copia_seguridad_Click()
'Crea la copia de seguridad del libro
    Call DatosConfigMesAnterior.CrearBackupModeloSigeSol
End Sub

Private Sub cmb_genera_xml_Click()
'Crea el archivo XML
    Call CreaArchivosXML
End Sub

Private Sub cbx_nombre_modelo_Change()
'Agrega el balor del nombre a la tabla de la hoja de calculo y recoge los nombres de las otras celdas
    objTblDatosEncavezado.DataBodyRange(1, 2).Value = Me.cbx_nombre_modelo.Value
    Me.txt_id_num_modelo.Value = objTblDatosEncavezado.DataBodyRange(2, 2).Value
    Me.txt_sub_num_modelo.Value = objTblDatosEncavezado.DataBodyRange(3, 2).Value
    Me.txt_covariante.Value = objTblDatosEncavezado.DataBodyRange(4, 2).Value
    Me.txt_centro_informante.Value = objTblDatosEncavezado.DataBodyRange(5, 2).Value
    Me.txt_checha_acumulado.Value = objTblDatosEncavezado.DataBodyRange(6, 2).Value
    Me.txt_fecha_confeccion.Value = objTblDatosEncavezado.DataBodyRange(7, 2).Value
    Me.txt_estado.Value = objTblDatosEncavezado.DataBodyRange(8, 2).Value
    Me.txt_observaciones.Value = objTblDatosEncavezado.DataBodyRange(9, 2).Value
    Me.txt_tipo_modelo.Value = objTblDatosEncavezado.DataBodyRange(10, 2).Value
    Me.txt_nombre_xml.Value = Hoja2.Range("C18").Value
    Me.txt_nombre_zip.Value = Hoja2.Range("C19").Value
End Sub

Private Sub cmb_ruta_archivo_Click()
'Obtiene la ruta del modelo origen para despues abrirlo, recorrer sus hojas y cargar los datos en el modelo destino

    strRutaOrigen = Application.GetOpenFilename("Archivos de Excel (*.xlsx;*.xlsm;*.xls),*.xlsx;*.xlsm;*.xls", , "Seleccione un Archivo", , False)
    If strRutaOrigen = False Then
        MsgBox "Seleccione un archivo"
    Else
        Me.txt_ruta_archivo_origen.Text = strRutaOrigen
        
        Call CargarDatosDeOrigen
        Application.Visible = False
    End If
    
End Sub

Private Sub CargarDatosDeOrigen()
'Procedimiento que realiza la carga de datos al modelo destino

    Dim strNombreHojaOrigen As String
    Dim strNombreHojaDestino As String
    Dim matrizAuxiliar() As Variant
    Dim i As Long, j As Long
    
    contador = 0
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    Set wbOrigen = Workbooks.Open(strRutaOrigen, 0, True)
    wbOrigen.Windows(1).Visible = False
    ThisWorkbook.Activate
    
    If wbOrigen.Name = "modelos_sector_empresarial_1.6_gag_sin_vinculo.xlsm" Then
        MsgBox "Se van a inportar los datos de los modelos en las hojas correspondientes." & VBA.Constants.vbCrLf & "Espere un momento hasta que se termine la importacion", vbInformation, "INFORMACION"
        For Each wsOrigen In wbOrigen.Worksheets
            strNombreHojaOrigen = wsOrigen.Name
            Select Case strNombreHojaOrigen
                Case "5920"
                    Set wsDestino = wbEsteLibro.Worksheets(strNombreHojaOrigen)
                    ReDim matrizAuxiliar(169, 3) As Variant
                    For i = 1 To 169
                        For j = 1 To 3
                            matrizAuxiliar(i - 1, j - 1) = wsOrigen.Cells(i + 12, j + 8).Value2
                        Next j
                    Next i
                    For i = 1 To 169
                        For j = 1 To 3
                            wsDestino.Cells(i + 3, j + 1).Value = matrizAuxiliar(i - 1, j - 1)
                        Next j
                    Next i
                Case "5921"
                    Set wsDestino = wbEsteLibro.Worksheets(strNombreHojaOrigen)
                    ReDim matrizAuxiliar(127, 3) As Variant
                    For i = 1 To 127
                        For j = 1 To 3
                            matrizAuxiliar(i - 1, j - 1) = wsOrigen.Cells(i + 11, j + 7).Value2
                        Next j
                    Next i
                    For i = 1 To 127
                        For j = 1 To 3
                            wsDestino.Cells(i + 3, j + 1).Value = matrizAuxiliar(i - 1, j - 1)
                        Next j
                    Next i
                Case "5924"
                    Set wsDestino = wbEsteLibro.Worksheets(strNombreHojaOrigen)
                    ReDim matrizAuxiliar(18, 3) As Variant
                    For i = 1 To 18
                        For j = 1 To 3
                            matrizAuxiliar(i - 1, j - 1) = wsOrigen.Cells(i + 11, j + 8).Value2
                        Next j
                    Next i
                    For i = 1 To 18
                        For j = 1 To 3
                            wsDestino.Cells(i + 3, j + 1).Value = matrizAuxiliar(i - 1, j - 1)
                        Next j
                    Next i
                Case "5925"
                    Set wsDestino = wbEsteLibro.Worksheets(strNombreHojaOrigen)
                    ReDim matrizAuxiliar(16, 3) As Variant
                    For i = 1 To 16
                        For j = 1 To 3
                            matrizAuxiliar(i - 1, j - 1) = wsOrigen.Cells(i + 11, j + 8).Value2
                        Next j
                    Next i
                    For i = 1 To 16
                        For j = 1 To 3
                            wsDestino.Cells(i + 3, j + 1).Value = matrizAuxiliar(i - 1, j - 1)
                        Next j
                    Next i
                Case "5926"
                    Set wsDestino = wbEsteLibro.Worksheets(strNombreHojaOrigen)
                    ReDim matrizAuxiliar(22, 3) As Variant
                    For i = 1 To 22
                        For j = 1 To 3
                            matrizAuxiliar(i - 1, j - 1) = wsOrigen.Cells(i + 8, j + 7).Value2
                        Next j
                    Next i
                    For i = 1 To 22
                        For j = 1 To 3
                            wsDestino.Cells(i + 3, j + 1).Value = matrizAuxiliar(i - 1, j - 1)
                        Next j
                    Next i
                Case "5927"
                    Set wsDestino = wbEsteLibro.Worksheets(strNombreHojaOrigen)
                    ReDim matrizAuxiliar(9, 3) As Variant
                    For i = 1 To 9
                        For j = 1 To 3
                            matrizAuxiliar(i - 1, j - 1) = wsOrigen.Cells(i + 9, j + 8).Value2
                        Next j
                    Next i
                    For i = 1 To 9
                        For j = 1 To 3
                            wsDestino.Cells(i + 3, j + 1).Value = matrizAuxiliar(i - 1, j - 1)
                        Next j
                    Next i
            End Select
            contador = contador + 1
        Next wsOrigen
        MsgBox "Se han importado todos los datos de las " & contador - 2 & " Hojas del libro"
    Else
        MsgBox "No ha elegido el modelo de excel valido." & VBA.Constants.vbCrLf & "Debe elegir el modelo con el nombre de: modelos_sector_empresarial_1.6_gag_sin_vinculo.xlsm", vbCritical, "ALERTA"
        Me.txt_ruta_archivo_origen.Text = ""
    End If
        
    wbOrigen.Close
    
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
End Sub

Private Sub cmb_cerrar_Click()
    Application.Visible = True
    Me.Hide
End Sub

Private Sub txt_checha_acumulado_Change()
'cambia la fecha
    Hoja2.Range("F1").Value = Me.txt_checha_acumulado.Text
End Sub

Private Sub txt_fecha_confeccion_Change()
'cambia la fecha
    Hoja2.Range("F2").Value = Me.txt_fecha_confeccion.Text
End Sub

Private Sub UserForm_Terminate()
    Set objTblDatos = Nothing
    Set objTblDatosEncavezado = Nothing
    Set control = Nothing
    Set wsOrigen = Nothing
    Set wsDestino = Nothing
    Set wbEsteLibro = Nothing
    Set wbOrigen = Nothing
    
    Application.Visible = True
    Me.Hide
    ThisWorkbook.Save
'    Application.Quit
    
End Sub


