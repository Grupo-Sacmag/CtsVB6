VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Begin VB.Form Resultado1 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   Caption         =   "Estado de resultados"
   ClientHeight    =   8355
   ClientLeft      =   60
   ClientTop       =   750
   ClientWidth     =   7080
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8355
   ScaleWidth      =   7080
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   720
      Top             =   3240
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSFlexGridLib.MSFlexGrid Res1 
      Height          =   6015
      Left            =   600
      TabIndex        =   0
      Top             =   1320
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   10610
      _Version        =   393216
      Rows            =   50
      Cols            =   5
      FixedCols       =   0
      ForeColorFixed  =   -2147483634
      BackColorBkg    =   16777215
      GridColorFixed  =   -2147483634
      GridLines       =   0
      GridLinesFixed  =   0
      BorderStyle     =   0
      Appearance      =   0
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      Caption         =   "Label2"
      Height          =   495
      Left            =   360
      TabIndex        =   2
      Top             =   240
      Width           =   5415
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Caption         =   "Label1"
      Height          =   495
      Left            =   360
      TabIndex        =   1
      Top             =   720
      Width           =   5415
   End
   Begin VB.Menu imp 
      Caption         =   "Impresión"
      Begin VB.Menu impres 
         Caption         =   "Estado de resultados"
      End
   End
   Begin VB.Menu ReEdi 
      Caption         =   "&Edicion"
      Begin VB.Menu ResCopiar 
         Caption         =   "&Copiar"
      End
   End
End
Attribute VB_Name = "Resultado1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim VentaTotal As Currency, sum1 As Currency, sum2 As Currency, ren As Integer, InicioVenta As Integer
Dim FinVenta As Integer, FinalRubro As Integer, ConceptoFinal, ConceptoInicial
Dim sum3 As Currency, redaccion As String

Sub HojaDi1()
   Resultado1.Width = 7300 / 0.9
   Form_Resize
   Res1.Clear
   Rem Printer.Font = "Courier New"
   Rem Printer.FontSize = 10
   Rem CommonDialog1.FontName = Printer.Font
   Rem CommonDialog1.FontSize = Printer.FontSize
   Resultado1.Caption = "Cg: Estados financieros "
   Res1.FixedCols = 0
   Res1.GridLinesFixed = flexGridNone
   Res1.GridLines = flexGridNone
   Res1.ColWidth(0) = 500
   Res1.ColWidth(1) = 3200
   For I = 2 To 3: Res1.ColWidth(I) = 1200: Next I
   Res1.ColWidth(I) = 600
   Res1.Row = 0: Res1.Col = 0
   Res1.CellFontName = verdana: Res1.CellAlignment = 3: Res1.CellFontSize = 8
   Res1.CellForeColor = vbBlue
   Res1.CellFontBold = True: Res1.Text = "#"
   Res1.Row = 0: Res1.Col = 1
   Res1.CellFontName = verdana: Res1.CellAlignment = 3: Res1.CellFontSize = 8
   Res1.CellForeColor = vbBlue
   Res1.CellFontBold = True: Res1.Text = "C U E N T A"
   Res1.Row = 0: Res1.Col = 2
   Res1.CellFontName = verdana: Res1.CellAlignment = 3: Res1.CellFontSize = 8
   Res1.CellForeColor = vbBlue
   Res1.CellFontBold = True: Res1.Text = "PARCIAL"
   Res1.Row = 0: Res1.Col = 3
   Res1.CellFontName = verdana: Res1.CellAlignment = 3: Res1.CellFontSize = 8
   Res1.CellForeColor = vbBlue
   Res1.CellFontBold = True: Res1.Text = "IMPORTE"
   Res1.Row = 0: Res1.Col = 4
   Res1.CellFontName = verdana: Res1.CellAlignment = 3: Res1.CellFontSize = 8
   Res1.CellForeColor = vbBlue
   Res1.CellFontBold = True: Res1.Text = "  %  "
   Label2.FontBold = True
   Label2.Caption = RTrim(Datos.D1)
   Label1.FontBold = True
   Label1.Caption = "Estado de resultados por el periodo del 1 de " + LCase(RTrim(Mm(1))) + " al " + Str(dd(Mes)) + " de " + LCase(RTrim(Mm(Mes))) + " de " + Datos.a_o
End Sub
Sub chekt()
    For I = 1 To 3
        Select Case I
            Case 1
            If Val(ContrCatal.g1) > 0 Then FinalRubro = Val(ContrCatal.g1) + 1
            Case 2
            If Val(ContrCatal.g2) > 0 Then FinalRubro = Val(ContrCatal.g2) + 1
            Case 3
            If Val(ContrCatal.g2) > 0 Then FinalRubro = Val(ContrCatal.g3) + 1
        End Select
    Next I

End Sub
Sub Porcentajes()
   For r = 1 To Res1.Rows - 1
       If Res1.TextMatrix(r, 3) <> "" Then
          If (Res1.TextMatrix(r, 3) <> 0) And (VentaTotal <> 0) Then
             Res1.TextMatrix(r, 4) = Format((Res1.TextMatrix(r, 3) / VentaTotal * 100), "###0.00")
          End If
       End If
   Next r
End Sub

Sub ResCarga()
  Close
  Open "Contr.cat" For Random As 1 Len = Len(ContrCatal)
  Open "Catmay" For Random As 2 Len = Len(CATMAY)
  Rem ********/// Ventas  ///********
  For r = 4 To 5
    Get 1, r, ContrCatal
    chekt
    Select Case r
      Case 4
      InicioResultado = FinalRubro
      Case 5
      InicioVenta = FinalRubro
    End Select
  Next r
  Get 1, 6, ContrCatal: FinVenta = Val(ContrCatal.g1)
  ConceptoInicial = "INGRESOS"
  ConceptoFinal = "Ingresos totales "
  Ventas
  VentaTotal = sum1
  If sum1 <> 0 Then
    Res1.TextMatrix(ren, 1) = "Ingresos Totales"
  End If
  Rem ********/// Costos ///********
  Get 1, 4, ContrCatal
  InicioVenta = Val(ContrCatal.g1) + 1
  Get 1, 5, ContrCatal
  FinVenta = Val(ContrCatal.g2)
  ConceptoInicial = "COSTOS"
  ConceptoFinal = " Bruta "
  If FinVenta > InicioVenta Then
        Ventas
        
  End If
  
  Rem ********/// Gastos ///********
  Get 1, 5, ContrCatal
  InicioVenta = Val(ContrCatal.g2) + 1
  FinVenta = Val(ContrCatal.g3)

  ConceptoInicial = "GASTOS DE OPERACION"
  ConceptoFinal = " de operación"
  If FinVenta > InicioVenta Then
        Ventas
  End If
  Rem ********/// Otros ingresos ///********
  Get 1, 6, ContrCatal
  InicioVenta = Val(ContrCatal.g1) + 1
  FinVenta = Val(ContrCatal.g2)
  ConceptoInicial = "OTROS INGRESOS"
  ConceptoFinal = " "
  Ventas
  Rem ********/// Otros Gastos ///********
  Get 1, 6, ContrCatal
  InicioVenta = FinVenta + 1
  FinVenta = Val(ContrCatal.g3)
  ConceptoInicial = "OTROS GASTOS"
  ConceptoFinal = " Neta"
  If FinVenta > InicioVenta Then
            Ventas
  End If
  Rem ********/// Final  ///********
  If sum1 <> 0 Then
     Res1.Row = ren
     Res1.Col = 3
     Res1.CellFontUnderline = True
     Res1.Row = ren
     Res1.Col = 4
     Res1.CellFontUnderline = True

     Res1.Rows = ren + 1
  End If
  Porcentajes
End Sub
Sub Ventas()
  ENTRADA1 = 0
  For r = InicioVenta To FinVenta: Get 2, r, CATMAY
        If Val(CATMAY.B3) <> 0 Then
           ren = ren + 1: Res1.Row = ren
           If ENTRADA1 = 0 Then
              Res1.Col = 1: Res1.CellFontSize = Res1.CellFontSize: Res1.CellFontBold = True
              Res1.CellForeColor = vbBlue: Res1.Text = ConceptoInicial
              ren = ren + 1: Res1.Row = ren
              ENTRADA1 = 1
           End If
           Res1.TextMatrix(ren, 0) = Format(CATMAY.B1, "####0")
           Res1.TextMatrix(ren, 1) = CATMAY.B2
           Cantidad = Val(CATMAY.B3)
           Cantidad = Cantidad * -1
           Res1.TextMatrix(ren, 2) = Format(Cantidad, "###,###,##0.00")
           sum2 = sum2 + Cantidad
        End If
              
  Next r
  If sum2 <> 0 Then
           Res1.Col = 2: Res1.CellFontUnderline = True
           Res1.Col = 3: Res1.CellFontUnderline = True
           Res1.Col = 4: Res1.CellFontUnderline = True
           Cantidad = sum2
           Res1.TextMatrix(ren, 3) = Format(Cantidad, "###,###,##0.00")
           sum1 = sum1 + sum2
           sum2 = 0
           
           ren = ren + 1
           If sum1 > 0 Then
                Res1.TextMatrix(ren, 1) = "Utilidad" + ConceptoFinal
                Else
                Res1.TextMatrix(ren, 1) = "Perdida" + ConceptoFinal
           End If
  End If
   ResutadoAcumulado
End Sub
Sub ResutadoAcumulado()
   If sum1 <> 0 Then
       Cantidad = sum1
       Res1.TextMatrix(ren, 3) = Format(Cantidad, "###,###,##0.00")
   End If
End Sub

Private Sub Form_Load()
   sum1 = 0: sum2 = 0: sum3 = 0
   ren = 0
   HojaDi1
   ResCarga
End Sub

Private Sub Form_Resize()
   Res1.Height = ScaleHeight * 0.9
   Res1.Width = ScaleWidth * 0.9
   Label1.Width = ScaleWidth * 0.9
   Label2.Width = ScaleWidth * 0.9
End Sub

Sub impresora1()

    conteo = 0
    Rem Printer.CurrentY = Printer.CurrentY + sobrantehoja
    Rem FinBalance = Printer.ScaleHeight - sobrantehoja
    Printer.FontSize = 8
    Printer.FontBold = True
    Printer.FontSize = Printer.FontSize + 2
    Printer.Print
    Printer.Print
    centrar ancho2, (Printer.ScaleWidth), Label2.Caption
    Printer.CurrentX = ancho2
    Printer.Print Label2.Caption
    centrar ancho2, (Printer.ScaleWidth), Label1.Caption
    Printer.CurrentX = ancho2
    MientraS = Printer.CurrentX
    hasta = Len(Label1.Caption)
    Printer.Print Label1.Caption
    Rem MientraS = Printer.CurrentY
    ancholinea = Printer.DrawWidth
    Printer.DrawWidth = 5
    Rem Printer.Line (1250, Printer.CurrentY - 150)-(Printer.ScaleWidth - 1250, FinBalance), , B
    Printer.CurrentX = MientraS
    Printer.Print String(hasta, "-")
    Rem Printer.Line (MientraS, Printer.CurrentY)-(Hasta, Printer.CurrentY), , B
    Printer.Print Tab(16); "C U E N T A";
    Printer.Print Tab(45); "PARCIAL";
    Printer.Print Tab(64); "IMPORTE";
    Printer.Print Tab(82); "%"
    Printer.CurrentX = MientraS
    Printer.Print String(hasta, "-")
    Printer.Print
    Printer.FontBold = False
    Printer.FontSize = Printer.FontSize - 1

    Rem Printer.CurrentY = MientraS
    Printer.DrawWidth = ancholinea
    Rem sobrantehoja = (Printer.ScaleHeight - ((Res1.Rows) * 2 * Printer.TextHeight("B"))) / 2
    Rem sobrantehoja = sobrantehoja - Printer.CurrentY / 2
    Rem Printer.CurrentY = Printer.CurrentY + sobrantehoja
    For r = 1 To Res1.Rows - 1
      conteo = conteo + 1
      yaseimprimio = 0
      For l = 1 To 4
         Select Case l
            Case 2 To 4
            Tabu_l = Tabu_l + (Res1.ColWidth(l - 1) + 600)
            Case 1
            Tabu_l = 1500
         End Select
         Printer.CurrentX = Tabu_l
         If Res1.TextMatrix(r, l) <> "" Then
            
            bala = Res1.TextMatrix(r, l)
            If Val(bala) <> 0 Then
                    Select Case l
                         Case 2
                         If (Res1.TextMatrix(r, (l + 1))) <> "" Then
                                Posicion = Printer.CurrentX
                                Printer.CurrentY = Printer.CurrentY + 150
                                Printer.Print String(13, "_");
                                Printer.CurrentY = Printer.CurrentY - 150
                                Printer.CurrentX = Posicion
                                
                         End If
                         Case 3, 4
                         If (r < (Res1.Rows - 1)) Then
                            If (Res1.TextMatrix((r + 1), l)) <> "" Then
                                Posicion = Printer.CurrentX
                                If l = 3 Then
                                    Tabu_l1 = Printer.CurrentX
                                    Printer.CurrentY = Printer.CurrentY + 150
                                    Printer.Print String(13, "_");
                                    Printer.CurrentY = Printer.CurrentY - 150
                                    
                                    Else
                                    Printer.Print String(6, " ");
                                    Tabu_l3 = Printer.CurrentX
                                    Printer.CurrentY = Printer.CurrentY + 150
                                    Printer.Print String(7, "_");
                                    Printer.CurrentY = Printer.CurrentY - 150
                                    
                                End If
                                Printer.CurrentX = Posicion
                                
                            End If
                         End If
                                                  
                     End Select

                         
                    valor$ = Format(bala, "##,###,##0.00"): uso$ = "##,###,##0.00"
                    pone = 0: colocar pone, valor$, uso$:
                    Printer.CurrentX = Printer.CurrentX + pone
                        
                    Printer.Print valor$;
                    Printer.FontUnderline = False
                Else
                    
                    Select Case bala
                        Case "INGRESOS", "COSTOS", "GASTOS DE OPERACION" _
                             , "OTROS INGRESOS", "OTROS GASTOS"
                            Printer.FontBold = True
                            Printer.Print bala;
                            Printer.FontBold = False
                                                  
                         Case Else
                            Printer.Print bala;
                    End Select
                    
            End If
         
salida:
      End If

      Next l
      Printer.Print
      If (r = (Res1.Rows - 1)) Then
         Printer.CurrentX = Tabu_l1
         Posicion = Printer.CurrentX
         Printer.CurrentY = Printer.CurrentY + 50
         Printer.Print String(13, "=");
         Printer.CurrentX = Tabu_l3
         Printer.Print String(7, "=")
         Printer.CurrentY = Printer.CurrentY - 50
      End If
      Printer.Print
      If conteo = (Tam_imp - 2) Then
             conteo = 0
      End If

    Next r
    Printer.EndDoc

End Sub

Private Sub Form_Unload(Cancel As Integer)
   Rem nadita
   Clipboard.Clear
End Sub

Private Sub impres_Click()
       
       impresora1

End Sub

Private Sub Res1_DblClick()
    res1_KeyPress 13
End Sub

Private Sub res1_KeyPress(KeyAscii As Integer)
 If KeyAscii = 27 Then Unload Resultado1
 If (KeyAscii = 13) And (Res1.TextMatrix(Res1.Row, Res1.Col) <> "") Then
    bala = Res1.TextMatrix(Res1.Row, Res1.Col)
    If Val(bala) > 0 Then
     Select Case Res1.Col
          Case 0
           Close
           Open "Catmay" For Random As 1 Len = Len(CATMAY)
           cm = LOF(1) / Len(CATMAY)
           For r = 1 To cm: Get 1, r, CATMAY
              If Val(CATMAY.B1) = Res1.TextMatrix(Res1.Row, 0) Then
                trcta.inicia = Val(CATMAY.B4)
                trcta.termina = Val(CATMAY.B5)
                trcta.nombre = RTrim(CATMAY.B2)
                trcta.num = 1
                If trcta.inicia < trcta.termina Then
                        Anexo.Show 1
                        Clipboard.Clear
                        Else
                        MsgBox "La cuenta solicitada no contiene auxiliares", vbCritical
                End If
              End If
           Next r
           Close
          Case 5
             
            Rem Select Case bala
               Rem Case 3000
                 Rem Resultado1.Show 1
                 Rem Exit Sub
            Rem End Select
           Close
           
           Open "Catmay" For Random As 1 Len = Len(CATMAY)
           cm = LOF(1) / Len(CATMAY)
           For r = 1 To cm: Get 1, r, CATMAY
              If Val(CATMAY.B1) = Res1.TextMatrix(Res1.Row, 5) Then
                trcta.inicia = Val(CATMAY.B4)
                trcta.termina = Val(CATMAY.B5)
                trcta.num = -1
                trcta.nombre = RTrim(CATMAY.B2)
                If trcta.inicia < trcta.termina Then
                        Anexo.Show 1
                        Else
                        MsgBox "La cuenta solicitada no contiene auxiliares", vbCritical
                End If
              End If
           Next r
           Close
    End Select
    End If
 End If
End Sub

Private Sub ResCopiar_Click()
   Clipboard.Clear
   Res1.RowSel = Res1.Rows - 1
   Res1.ColSel = Res1.Cols - 1
   Clipboard.SetText Clipboard.GetText + Label2.Caption & Chr(13) & Chr(10)
   Clipboard.SetText Clipboard.GetText + Label1.Caption & Chr(13) & Chr(10)
   For I = 0 To Res1.RowSel
      For f = 0 To Res1.ColSel
            Clipboard.SetText Clipboard.GetText + Res1.TextMatrix(I, f)
            If f < Res1.ColSel Then
                Clipboard.SetText Clipboard.GetText & Chr(9)
            End If
      Next f
      Clipboard.SetText Clipboard.GetText & Chr(13) & Chr(10)
   Next I
   difer = Res1.RowSel - Res1.Row

End Sub
