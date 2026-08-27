VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CAPT 
   Caption         =   "FORMATO DE CAPTURA"
   ClientHeight    =   6585
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   9630
   Icon            =   "CAPT.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6585
   ScaleWidth      =   9630
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   630
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   9630
      _ExtentX        =   16986
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      Begin MSComctlLib.ImageList ImageList1 
         Left            =   480
         Top             =   120
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         MaskColor       =   12632256
         _Version        =   393216
      End
   End
   Begin VB.TextBox Text1 
      Height          =   525
      Left            =   240
      TabIndex        =   2
      Top             =   480
      Width           =   6615
   End
   Begin VB.CheckBox Check1 
      Caption         =   "COSTOS"
      Height          =   255
      Left            =   7320
      TabIndex        =   1
      Top             =   720
      Width           =   1695
   End
   Begin MSFlexGridLib.MSFlexGrid ASIENTO 
      Height          =   4695
      Left            =   240
      TabIndex        =   0
      Top             =   1080
      Width           =   9015
      _ExtentX        =   15901
      _ExtentY        =   8281
      _Version        =   393216
      FixedCols       =   0
   End
   Begin VB.Menu CAR 
      Caption         =   "&Archivo"
      Begin VB.Menu CCamb 
         Caption         =   "&Cambio de Archivo"
      End
      Begin VB.Menu CGuar 
         Caption         =   "&Guardar Aplicacion"
      End
      Begin VB.Menu CSEP1 
         Caption         =   "-"
      End
      Begin VB.Menu CSal 
         Caption         =   "&Salir"
      End
   End
End
Attribute VB_Name = "CAPT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
  Dim imgX As ListImage
    Dim imgY As ListImage
    Dim imgZ As ListImage
    Dim imgW As ListImage
    MiArchivo = Dir("C:\GconTA", vbDirectory)
    Rem ******   Verifica que Exista de controles *****
    If MiArchivo = "" Then
       Rem respuesta = MsgBox("No existe el Subdirectorio Controles desea crearlo ", vbYesNo, "Contabilidad General ")
       Rem If respuesta = vbYes Then
              MkDir "C:\GconTA"
       Rem End If
    End If
    Ruta_Acceso_Contr = "C:\GconTA"
    Ruta_Acceso = App.Path
    Toolbar1.Style = tbrFlat
    Toolbar1.Align = 1
    ' Carga imágenes en el control ImageList.
    Set imgX = ImageList1.ListImages. _
    Add(, "Cambiar", LoadPicture(Ruta_Acceso + "\open.bmp"))
    Set imgX = ImageList1.ListImages. _
        Add(, "Polizas", LoadPicture(Ruta_Acceso + "\note12.ico"))
    Set imgX = ImageList1.ListImages. _
    Add(, "guardar", LoadPicture(Ruta_Acceso + "\save.bmp"))
    Toolbar1.ImageList = ImageList1
    Set imgY = ImageList1.ListImages. _
    Add(, "Imprimir", LoadPicture(Ruta_Acceso + "\Print.bmp"))
    Set imgZ = ImageList1.ListImages. _
    Add(, "Borrcta", LoadPicture(Ruta_Acceso + "\borrcta.bmp"))
    Set imgZ = ImageList1.ListImages. _
    Add(, "Borrscta", LoadPicture(Ruta_Acceso + "\borrscta.bmp"))
    Set imgZ = ImageList1.ListImages. _
    Add(, "Insecta", LoadPicture(Ruta_Acceso + "\inscta.bmp"))
    Set imgW = ImageList1.ListImages. _
    Add(, "CatCta", LoadPicture(Ruta_Acceso + "\CatCta.bmp"))
    Set imgW = ImageList1.ListImages. _
    Add(, "CatsCta", LoadPicture(Ruta_Acceso + "\tarjeta.bmp"))
    
    Dim btnX As Button
    Rem Dim btnY As Button
    Rem Dim btnZ As Button
    Rem Dim btnW As Button
    Toolbar1.Buttons.Add , , , tbrPlaceholder
    Rem Toolbar2.Buttons.Add , , , tbrPlaceholder
    Rem Toolbar3.Buttons.Add , , , tbrPlaceholder
    Rem Toolbar4.Buttons.Add , , , tbrPlaceholder
    Set btnX = Toolbar1.Buttons.Add(, "Polizas", , tbrDefault, "Polizas")
    btnX.ToolTipText = "Polizas"
    Set btnX = Toolbar1.Buttons.Add(, "Cambiar", , tbrDefault, "Cambiar")
    btnX.ToolTipText = "Cambiar Subdirectorio"
    btnX.Description = btnX.ToolTipText
    Set btnX = Toolbar1.Buttons.Add(, "guardar", , tbrDefault, "guardar")
    btnX.ToolTipText = "Guardar aplicación."
    btnX.Description = btnX.ToolTipText
    Set btnY = Toolbar1.Buttons.Add(, "Imprimir", , tbrDefault, "Imprimir")
    btnY.ToolTipText = "Imprimir Cheque"
    btnY.Description = btnY.ToolTipText
    Set btnZ = Toolbar1.Buttons.Add(, "Borrcta", , tbrDefault, "Borrcta")
    btnZ.ToolTipText = "Borrar cuenta"
    btnZ.Description = btnZ.ToolTipText
    Set btnZ = Toolbar1.Buttons.Add(, "Borrscta", , tbrDefault, "Borrscta")
    btnZ.ToolTipText = "Borrar subcta."
    btnZ.Description = btnZ.ToolTipText
    Set btnZ = Toolbar1.Buttons.Add(, "Insecta", , tbrDefault, "Insecta")
    btnZ.ToolTipText = "Insertar subcta."
    Set btnW = Toolbar1.Buttons.Add(, "CatCta", , tbrDefault, "CatCta")
    btnW.ToolTipText = "Consultar Catalogo de Cuentas."
    Set btnW = Toolbar1.Buttons.Add(, "CatsCta", , tbrDefault, "CatsCta")
    btnW.ToolTipText = "Localizar Subcuentas."
    
    Rem inicio
    z1 = "##,###,##0.00"
    Mm(1) = "ENERO": Mm(2) = "FEBRERO": Mm(3) = "MARZO": Mm(4) = "ABRIL"
    Mm(5) = "MAYO": Mm(6) = "JUNIO": Mm(7) = "JULIO": Mm(8) = "AGOSTO"
    Mm(9) = "SEPTIEMBRE": Mm(10) = "OCTUBRE": Mm(11) = "NOVIEMBRE": Mm(12) = "DICIEMBRE"
    Mm(13) = "INCORPORACION":
    dd(1) = 31: dd(2) = 28: dd(3) = 31: dd(4) = 30
    dd(5) = 31: dd(6) = 30: dd(7) = 31: dd(8) = 31
    dd(9) = 30: dd(10) = 31: dd(11) = 30: dd(12) = 31
    dd(13) = 3
    ASIENTO.Cols = 10: ASIENTO.Rows = 50
    ASIENTO.Row = 0
    ASIENTO.Col = 0: ASIENTO.ColWidth(0) = 600: ASIENTO.CellAlignment = 4: ASIENTO.Text = "Cuenta"
    ASIENTO.Col = 1: ASIENTO.ColWidth(1) = 600:  ASIENTO.CellAlignment = 4: ASIENTO.Text = "SubCta"
    ASIENTO.Col = 2: ASIENTO.ColWidth(2) = 3350:  ASIENTO.CellAlignment = 4: ASIENTO.Text = "Nombre"
    ASIENTO.Col = 3: ASIENTO.ColWidth(3) = 1200:  ASIENTO.CellAlignment = 4: ASIENTO.Text = "Parcial"
    ASIENTO.Col = 4: ASIENTO.ColWidth(4) = 1100:  ASIENTO.CellAlignment = 4: ASIENTO.Text = "Debe"
    ASIENTO.Col = 5: ASIENTO.ColWidth(5) = 1100:  ASIENTO.CellAlignment = 4: ASIENTO.Text = "Haber"
    ASIENTO.Col = 6: ASIENTO.ColWidth(6) = 80
    ASIENTO.Col = 7: ASIENTO.ColWidth(7) = 80
    ASIENTO.Col = 8: ASIENTO.ColWidth(8) = 80
    ASIENTO.Col = 9: ASIENTO.ColWidth(9) = 80
    ASIENTO.Row = 1:

End Sub
