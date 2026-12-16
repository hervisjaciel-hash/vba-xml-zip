VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mcCreaPieDeFolmulario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

'=========================================================>
'Proyecto:       vba-xml-zip
'M�dulo:         CrearEjecutable
'Descripci�n:    Crea el archivo ejecutable que pone el co>
'Autor:          Jaciel Jorge Hervis Gil
'Versi�n:        2.1.0
'Fecha:          10/12/2026
'Copyright:      (c) 2026 Jaciel Hervis. Todos los derecho>
'Licencia:       Propietaria - Todos los derechos reservad>
'=========================================================

'VARIABLES A NIVEL DE MODULO
'===========================
''Variables para crear los controles de etiqueta para el pie de formulario
Private MyFondoPieFormulario As MSForms.Label
Private MyTextoPieDeFormulario As MSForms.Label
'------------------------------------------------------------------------


'Variables para las propiedades del pie de folmulario
Private pFondoPieDeFolmulario As Long
Private pColorTextoPieDeFolmulario As Long
Private pLongLargoEtiketa As Long
Private pLongAnchoEtiketa As Long
Private pLongTopeEtiketa As Long
Private pLongIzquierdaEtiketa As Long
Private pMensajeCaptionEtiketa As String
Private pLongTamanoLetraEtiketa As Long


'Evento inisiador de la clase
Private Sub Class_Initialize()
    pFondoPieDeFolmulario = VBA.ColorConstants.vbBlue
    pColorTextoPieDeFolmulario = VBA.ColorConstants.vbWhite
    pLongLargoEtiketa = 200
    pLongAnchoEtiketa = 25
    pLongTopeEtiketa = 0
    pLongIzquierdaEtiketa = 0
End Sub
'------------------------------------------------------------------------------------------

'===============================================================
'PROPIEDADES DEL FOLMULARIO
'===============================================================
'
'
'Propiedad de Color de fondo
Public Property Let FondoPieDeFolmulario(ByVal ColorFondo As Long)
    pFondoPieDeFolmulario = ColorFondo
End Property
Public Property Get FondoPieDeFolmulario() As Long
    FondoPieDeFolmulario = pFondoPieDeFolmulario
End Property
'--------------------------------------------------------------------------------------------

'Propiedad de Color de Pie de folmulario Texto
Public Property Let ColorTextoPieDeFolmulario(ByVal Colortexto As Long)
    pColorTextoPieDeFolmulario = Colortexto
End Property
Public Property Get ColorTextoPieDeFolmulario() As Long
    ColorTextoPieDeFolmulario = pColorTextoPieDeFolmulario
End Property
'--------------------------------------------------------------------------------------------

'Propiedad de Altura de la etiketa Pie de folmulario Height
Public Property Let LongLargoEtiketa(ByVal LongitudAltura As Long)
    pLongLargoEtiketa = LongitudAltura
End Property
Public Property Get LongLargoEtiketa() As Long
    LongLargoEtiketa = pLongLargoEtiketa
End Property
'--------------------------------------------------------------------------------------------

'Propiedad de Anchura de la etiketa Pie de folmulario width
Public Property Let LongAnchoEtiketa(ByVal LongitudAnchura As Long)
    pLongAnchoEtiketa = LongitudAnchura
End Property
Public Property Get LongAnchoEtiketa() As Long
    LongAnchoEtiketa = pLongAnchoEtiketa
End Property
'--------------------------------------------------------------------------------------------

'Propiedad de Tope de la Etiketa Pie de folmulario Top
Public Property Let LongTopeEtiketa(ByVal LongitudTope As Long)
    pLongTopeEtiketa = LongitudTope
End Property
Public Property Get LongTopeEtiketa() As Long
    LongTopeEtiketa = pLongTopeEtiketa
End Property
'--------------------------------------------------------------------------------------------

'Propiedad de Izquierda de la etiqueta Pie de folmulario Left
Public Property Let LongIzquierdaEtiketa(ByVal LongitudIzquierda As Long)
    pLongIzquierdaEtiketa = LongitudIzquierda
End Property
Public Property Get LongIzquierdaEtiketa() As Long
    LongIzquierdaEtiketa = pLongIzquierdaEtiketa
End Property
'--------------------------------------------------------------------------------------------

'Propiedad de Caption de la etiqueta Pie de folmulario Left
Public Property Let MensajeCaptionEtiketa(ByVal MensajeEtiketa As String)
    pMensajeCaptionEtiketa = MensajeEtiketa
End Property
Public Property Get MensajeCaptionEtiketa() As String
    MensajeCaptionEtiketa = pMensajeCaptionEtiketa
End Property
'--------------------------------------------------------------------------------------------

'Metodo para crear un pie de folmulario
Public Sub CreaPieDeFolmulario(NombreFormulario As UserForm)
    Set MyFondoPieFormulario = NombreFormulario.Controls.Add("Forms.Label.1", "lblFondoPieFormulario")
    Set MyTextoPieDeFormulario = NombreFormulario.Controls.Add("Forms.Label.1", "lblTextoPieFormulario")
    
    With MyFondoPieFormulario
        .Left = pLongIzquierdaEtiketa '0
        .Width = pLongLargoEtiketa 'NombreFormulario.InsideWidth
        .Height = pLongAnchoEtiketa '25
        .Top = pLongTopeEtiketa 'NombreFormulario.InsideHeight - .Height
        
        .BackColor = pFondoPieDeFolmulario
        .TextAlign = fmTextAlignCenter
    End With
    
    With MyTextoPieDeFormulario
        .Width = NombreFormulario.InsideWidth / 2
        .Left = NombreFormulario.InsideWidth - .Width - 5
        .Height = MyFondoPieFormulario.Height / 2
        .Top = NombreFormulario.InsideHeight - (MyFondoPieFormulario.Height / 2) - (MyTextoPieDeFormulario.Height / 2)
        Dim textSize As Integer
        textSize = .Height - 2
        .TextAlign = fmTextAlignRight
'        .AutoSize = True
        .BackStyle = fmBackStyleTransparent
        .Caption = pMensajeCaptionEtiketa
        .ForeColor = pColorTextoPieDeFolmulario
        With .Font
            .Name = "arial"
            .Size = textSize
            .Underline = False
            .Italic = True
        End With
    End With
End Sub


'Evento que termina la clase
Private Sub Class_Terminate()
    Set MyFondoPieFormulario = Nothing
    Set MyTextoPieDeFormulario = Nothing
End Sub
