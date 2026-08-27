VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MayorAuxiliar 
   Caption         =   "Auxiliar de Mayor"
   ClientHeight    =   6570
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   9960
   Icon            =   "MayorAuxiliar.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6570
   ScaleWidth      =   9960
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   630
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   9960
      _ExtentX        =   17568
      _ExtentY        =   1111
      ButtonWidth     =   609
      ButtonHeight    =   953
      Appearance      =   1
      _Version        =   393216
      Begin MSComctlLib.ImageList ImageList1 
         Left            =   7440
         Top             =   0
         _ExtentX        =   1005
         _ExtentY        =   1005
         BackColor       =   -2147483643
         MaskColor       =   12632256
         _Version        =   393216
      End
   End
   Begin MSFlexGridLib.MSFlexGrid AxMayor 
      Height          =   5295
      Left            =   240
      TabIndex        =   0
      Top             =   720
      Width           =   8535
      _ExtentX        =   15055
      _ExtentY        =   9340
      _Version        =   393216
      BackColorBkg    =   14737632
      BorderStyle     =   0
      Appearance      =   0
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   375
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   7695
   End
   Begin VB.Menu CTA 
      Caption         =   "&Cuenta"
      Begin VB.Menu CTAEle 
         Caption         =   "&Elegir"
      End
      Begin VB.Menu CTASep1 
         Caption         =   "-"
      End
      Begin VB.Menu CTAImp 
         Caption         =   "&Imprimir"
      End
      Begin VB.Menu CTASep2 
         Caption         =   "-"
      End
      Begin VB.Menu CTASale 
         Caption         =   "&Salida"
      End
   End
   Begin VB.Menu Me 
      Caption         =   "&Mes"
      Begin VB.Menu MEIni 
         Caption         =   "&Inicio"
         Begin VB.Menu MesIni1 
            Caption         =   "Incorporacion"
            Index           =   0
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes1"
            Index           =   1
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu MesIni1 
            Caption         =   "Mes12"
            Index           =   12
            Visible         =   0   'False
         End
      End
      Begin VB.Menu MESep1 
         Caption         =   "-"
      End
      Begin VB.Menu MEfin 
         Caption         =   "&Final"
         Begin VB.Menu MesFin1 
            Caption         =   "Enero"
            Index           =   1
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu MesFin1 
            Caption         =   "Mes12"
            Index           =   12
            Visible         =   0   'False
         End
      End
   End
   Begin VB.Menu Edicion 
      Caption         =   "&Edicion"
      Begin VB.Menu EditCopiar 
         Caption         =   "&Copiar"
         Shortcut        =   ^C
      End
      Begin VB.Menu EditSep1 
         Caption         =   "-"
      End
      Begin VB.Menu EditSelTodo 
         Caption         =   "&Seleccionar todo"
      End
   End
End
Attribute VB_Name = "MayorAuxiliar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim InicioBusqueda As Integer, FinBusqueda As Integer, Comprueba As Currency

Private Sub AxMayor_KeyPress(KeyAscii As Integer)
   On Error GoTo Zacatecas1
   Select Case KeyAscii
   Case 27
      Clipboard.Clear
      CTASale_Click
   Case 13
      Open "DATOS" For Random As 11 Len = Len(Datos)
      Get 11, 1, Datos
      llave = RTrim(Datos.No_arch)
      Close 11
      fechatran = Mid(AxMayor.TextMatrix(AxMayor.Row, 0), 4, 2)
      If fechatran = "00" Then fechatran = "13"
      Arch_act = llave + fechatran
      numpol = AxMayor.TextMatrix(AxMayor.Row, 1)
      Open Arch_act For Random As 3 Len = Len(oper)
      jm = LOF(3) / Len(oper)
      
      For r = 1 To jm: Get 3, r, oper
      If oper.identi = "A" Then
          If Val(oper.CTA) = numpol Then
                Rango_Inic = numpol
                Rango_Final = numpol
                ultimo1.num = r
                Mien_tras = Mes_Act
                Mes_Act = fechatran
                Exit For
          End If
      End If
      Next r
      Close 3
      Poliza1.ArPol.Visible = False
      Poliza1.verpoliza
      Poliza1.Show 1
      
      Unload Poliza1
      Mes_Act = Mien_tras
      ultimo.num = ultimo1.num
      ultimo.num = 0
   End Select
Zacatecas1:

End Sub

Private Sub CTAEle_Click()
   Rem VerAnte = AxMayor.Row - 1
    Rem If VerAnte <= 0 Then VerAnte = 1: ultimo1.renglon = 1
        
    Rem If (AxMayor.TextMatrix(VerAnte, 0) <> "") And (trcta.inicia > 0) Then
        
        Rem MsgBox "La anterior es una cuenta "
        Rem AxMayor.Col = 1
        
         Rem Else
        
        Close #1
        Load CatalCta
        
        CatalCta.Show 1
        If ultimo1.ubi = 1 Then
            Label1.FontBold = True
            Label1.Caption = "Auxiliar de Mayor " + Format(trcta.num, "####0") _
                             + " " + RTrim(trcta.nombre)
            Label1.Width = TextWidth(Label1.Caption) * 1.2
            Label1.FontUnderline = True
            ultimo1.ubi = 0
        End If
     Rem End If
   Clipboard.Clear
    
End Sub
Sub barra_htas1()
    Dim imgX As ListImage
    Toolbar1.Style = tbrFlat
    Toolbar1.Align = 4
    ' Carga imágenes en el control ImageList.
    Set imgX = ImageList1.ListImages. _
    Add(, "Copiar", LoadPicture(Ruta_Acceso + "\copy.bmp"))
        Set imgX = ImageList1.ListImages. _
    Add(, "Imprimir", LoadPicture(Ruta_Acceso + "\Print.bmp"))
        Set imgX = ImageList1.ListImages. _
    Add(, "CatCta", LoadPicture(Ruta_Acceso + "\CatCta.bmp"))
        Toolbar1.ImageList = ImageList1
    Dim btnX As Button
    Toolbar1.Buttons.Add , , , tbrPlaceholder
    Set btnX = Toolbar1.Buttons.Add(, "Copiar", , tbrDefault, "Copiar")
    btnX.ToolTipText = "Copiar"
        Set btnX = Toolbar1.Buttons.Add(, "Imprimir", , tbrDefault, "Imprimir")
    btnX.ToolTipText = "Imprimir el auxiliar"
        btnX.Description = btnX.ToolTipText
        Set btnX = Toolbar1.Buttons.Add(, "CatCta", , tbrDefault, "CatCta")
    btnX.ToolTipText = "Ver poliza"
      
End Sub

Private Sub CTAImp_Click()
     If AxMayor.Rows > 1 Then
      For i = 0 To AxMayor.Rows - 1
              Posicion = 0: AxMayor.Row = i
        For r = 0 To AxMayor.Cols - 1
              AxMayor.Col = r
              If r = 0 Then CC = 1 Else CC = r
              Posicion = Posicion + AxMayor.ColWidth(CC - 1)
            If AxMayor.TextMatrix(i, r) <> "" Then
               Printer.CurrentX = Posicion
               ContAlinea = 0
               If AxMayor.CellAlignment > 0 Then ContAlinea = AxMayor.CellAlignment: GoTo salte
               If AxMayor.ColAlignment(r) > 0 Then ContAlinea = AxMayor.ColAlignment(r)
salte:
               Select Case ContAlinea
                      Case 4
                       Printer.CurrentX = Printer.CurrentX + _
                            (AxMayor.ColWidth(r) - TextWidth(AxMayor.TextMatrix(i, r))) / 2
                       Printer.Print AxMayor.TextMatrix(i, r);
                      Case 0, 9
                       If IsNumeric(AxMayor.TextMatrix(i, r)) Then
                            Printer.CurrentX = Printer.CurrentX + _
                                 (AxMayor.ColWidth(r) - TextWidth(AxMayor.TextMatrix(i, r)))
                            Rem printer.CurrentX = printer.CurrentX + AxMayor.CellLeft
                            Printer.Print AxMayor.TextMatrix(i, r);
                            Else
                            Printer.Print AxMayor.TextMatrix(i, r);
                       End If
               End Select
            End If
        Next r
        Printer.Print
      Next i
      Printer.EndDoc
     End If
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
     Select Case Button.Key
       Case Is = "Copiar"
            EditSelTodo_Click
            EditCopiar_Click
       Case Is = "Imprimir"
            
       Case Is = "CatCta"
            
     End Select
End Sub

Private Sub CTASale_Click()
   ultimo1.renglon = 0
   Close
   Unload MayorAuxiliar
End Sub
Sub MostrarAxMay()
    AxMayor.Rows = 1
    AxMayor.Cols = 6
    AxMayor.Row = 0: AxMayor.Col = 0: AxMayor.CellFontBold = True
    AxMayor.ColWidth(0) = TextWidth("000/00/2004"): AxMayor.CellAlignment = 4: AxMayor.Text = "FECHA"
    AxMayor.Col = 1: AxMayor.CellFontBold = True
    AxMayor.ColWidth(1) = TextWidth("######"): AxMayor.CellAlignment = 4: AxMayor.Text = "POL"
    AxMayor.Col = 2: AxMayor.CellFontBold = True
    AxMayor.ColWidth(2) = TextWidth("LLLLLLLLLLLLLLLLLLLLLLLLLLLLLL"): AxMayor.CellAlignment = 4: AxMayor.Text = "CONCEPTO"
    AxMayor.Col = 3: AxMayor.CellFontBold = True
    AxMayor.ColWidth(3) = TextWidth("2222,222,222.22"): AxMayor.CellAlignment = 4: AxMayor.Text = "DEBE"
    AxMayor.Col = 4: AxMayor.CellFontBold = True
    AxMayor.ColWidth(4) = TextWidth("2222,222,222.22"): AxMayor.CellAlignment = 4: AxMayor.Text = "HABER"
    AxMayor.Col = 5: AxMayor.CellFontBold = True
    AxMayor.ColWidth(5) = TextWidth("2222,222,222.22"): AxMayor.CellAlignment = 4: AxMayor.Text = "SALDO"
    If RTrim(Datos.No_arch) > "" Then
        NumMes = InicioBusqueda
        If NumMes = 13 Then NumMes = 0
        For i = NumMes To FinBusqueda
                cadenames = i
                If i < 10 Then
                   cadenames = "0" + LTrim(i)
                   Else
                   cadenames = LTrim(i)
                End If
                If cadenames = "00" Then cadenames = "13"
                NombreArchivo = RTrim(Datos.No_arch) + cadenames
                Open NombreArchivo For Random As 3 Len = Len(oper)
                cm = LOF(3) / Len(oper)
            If cm > 0 Then
                For r = 1 To cm: Get 3, r, oper
                    If oper.identi = "A" Then
                          
                         If (Val(oper.fe)) <= 0 Then oper.fe = Str(dd(cadenames))
                         If Len(Trim(oper.fe)) < 2 Then oper.fe = "0" + Trim(oper.fe)
                         Descripcion = oper.descr: poliza = oper.CTA
                         fecha = oper.fe + "/" + (cadenames) + "/" + RTrim(Datos.a_o)
                    End If
                    If (trcta.num = Val(oper.CTA)) And ((oper.identi) = "B") Then
                        SALDO = SALDO + Val(oper.impte)
                       If oper.impte >= 0 Then
                            AxMayor.ColAlignment(1) = 4
                            AxMayor.AddItem fecha & Chr(9) & Format(poliza, "####0") & _
                                     Chr(9) & (" " + Descripcion) _
                                    & Chr(9) & Format(oper.impte, "#,##0.00;(#,##0.00)") _
                                    & Chr(9) & "" & Chr(9) & Format(SALDO, "#,##0.00;(#,##0.00)")
                            Else
                            AxMayor.AddItem fecha & Chr(9) & Format(poliza, "####0") _
                                    & Chr(9) & (" " + Descripcion) & Chr(9) & "" _
                                    & Chr(9) & Format(oper.impte, "#,##0.00;(#,##0.00)") _
                                    & Chr(9) & Format(SALDO, "#,##0.00;(#,##0.00)")
  
                       End If
                    End If
                Next r
                Close 3
                Else
                Close 3
                Rem Kill NombreArchivo
            End If
        Next i
        Else
        MsgBox "No existe el Nombre en archivo de Operaciones"
   End If
End Sub

Private Sub EditCopiar_Click()
   Clipboard.Clear
   Clipboard.SetText Clipboard.GetText + AxMayor.TextMatrix(0, 0) & Chr(9)
   For F = AxMayor.Col To AxMayor.ColSel
         Clipboard.SetText Clipboard.GetText + AxMayor.TextMatrix(0, F) & Chr(9)
   Next F
        Clipboard.SetText Clipboard.GetText + Chr(13)
   For i = AxMayor.Row To AxMayor.RowSel
           Clipboard.SetText Clipboard.GetText + AxMayor.TextMatrix(i, 0) & Chr(9)
      For F = AxMayor.Col To AxMayor.ColSel
            Clipboard.SetText Clipboard.GetText + AxMayor.TextMatrix(i, F) & Chr(9)
      Next F
      Clipboard.SetText Clipboard.GetText + Chr(13)
   Next i
   difer = AxMayor.RowSel - AxMayor.Row

End Sub

Private Sub EditSelTodo_Click()
    AxMayor.Row = 1
    AxMayor.Col = 1
    AxMayor.ColSel = AxMayor.Cols - 1
    AxMayor.RowSel = AxMayor.Rows - 1
End Sub

Private Sub Form_Load()
  Close 1
  Open "Datos" For Random As 1 Len = Len(Datos)
   FinDatos = LOF(1) / Len(Datos)
   Get 1, 1, Datos
  barra_htas1
  MayorAuxiliar.Caption = RTrim(Datos.D1) + " auxiliar de mayor"
    For i = 1 To 12
        MesIni1.Item(i).Visible = True
        MesIni1.Item(i).Caption = Mm(i)
        MesFin1.Item(i).Visible = True
        MesFin1.Item(i).Caption = Mm(i)
    Next i
    Label1.FontBold = True
    Label1.ForeColor = vbBlue
    Label1.Caption = "Elegir Cuenta y Periodo a Mostrar "
End Sub


Private Sub Form_Resize()
    AxMayor.Height = MayorAuxiliar.ScaleHeight - 1000
End Sub

Private Sub Form_Unload(Cancel As Integer)
   CTASale_Click
End Sub

Private Sub MesFin1_Click(Index As Integer)
   If (trcta.num > 0) And (InicioBusqueda > 0) Then
            Label1.Caption = Format(trcta.num, "####0") _
                             + " " + RTrim(trcta.nombre)
            Label1.Caption = Label1.Caption + " Del mes de " + RTrim(Mm(InicioBusqueda)) + " "
            FinBusqueda = Index
            If (InicioBusqueda <> 13) And FinBusqueda < InicioBusqueda Then
                    FinBusqueda = InicioBusqueda
            End If
            Label1.Caption = Label1.Caption + " al mes de " + RTrim(Mm(FinBusqueda)) + " " + Datos.a_o
            Label1.Width = TextWidth(Label1.Caption) * 1.2
            MostrarAxMay
            Else
            MsgBox "No se Eligio cuenta o mes de inicio"
   End If
End Sub

Private Sub MesIni1_Click(Index As Integer)
        
    If trcta.num > 0 Then
        Label1.Caption = "Auxiliar de Mayor " + Format(trcta.num, "####0") _
                             + " " + RTrim(trcta.nombre)
        If Index > 0 Then
              InicioBusqueda = Index
              Else
              InicioBusqueda = 13
        End If
      Label1.Caption = Label1.Caption + " Del mes de " + RTrim(Mm(InicioBusqueda)) + " "
      Label1.Width = TextWidth(Label1.Caption) * 1.2
      
      Else
      MsgBox "Primero seleccione la cuenta"
  End If
End Sub
