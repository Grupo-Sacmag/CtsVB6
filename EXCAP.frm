VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form EXCAP 
   BackColor       =   &H8000000B&
   Caption         =   "Captura por otros medios"
   ClientHeight    =   7080
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   7920
   Icon            =   "EXCAP.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   7080
   ScaleWidth      =   7920
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text2 
      Appearance      =   0  'Flat
      Height          =   285
      Left            =   3840
      TabIndex        =   6
      Top             =   600
      Width           =   3855
   End
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   960
      TabIndex        =   3
      Top             =   240
      Width           =   375
   End
   Begin VB.TextBox LTXT 
      Appearance      =   0  'Flat
      CausesValidation=   0   'False
      Height          =   285
      Left            =   120
      TabIndex        =   1
      Top             =   600
      Width           =   3495
   End
   Begin MSFlexGridLib.MSFlexGrid ExCp 
      Height          =   5775
      Left            =   120
      TabIndex        =   0
      Top             =   960
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   10186
      _Version        =   393216
      BackColor       =   -2147483634
      BackColorBkg    =   -2147483639
      HighLight       =   2
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Redacción:"
      Height          =   255
      Left            =   4560
      TabIndex        =   5
      Top             =   240
      Width           =   2055
   End
   Begin VB.Label Label2 
      Height          =   255
      Left            =   1440
      TabIndex        =   4
      Top             =   240
      Width           =   3015
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "Dia:"
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   240
      TabIndex        =   2
      Top             =   240
      Width           =   615
   End
   Begin VB.Menu ArCh 
      Caption         =   "&Archivo"
      Begin VB.Menu ArGdar 
         Caption         =   "&Guardar Poliza"
      End
      Begin VB.Menu ArSep1 
         Caption         =   "-"
      End
      Begin VB.Menu ArSal 
         Caption         =   "&Salida"
      End
   End
   Begin VB.Menu EdN 
      Caption         =   "&Edicion"
      Begin VB.Menu EDDes 
         Caption         =   "&Deshacer"
      End
      Begin VB.Menu EdSep1 
         Caption         =   "-"
      End
      Begin VB.Menu EDPGr 
         Caption         =   "&Pegar"
         Shortcut        =   ^V
      End
      Begin VB.Menu EdSep2 
         Caption         =   "-"
      End
      Begin VB.Menu EdCop 
         Caption         =   "&Copiar"
         Shortcut        =   ^C
      End
      Begin VB.Menu Ed 
         Caption         =   "-"
      End
      Begin VB.Menu EdElim 
         Caption         =   "&Eliminar"
      End
   End
   Begin VB.Menu VeE 
      Caption         =   "&Ver"
      Begin VB.Menu VeCta 
         Caption         =   "&Cuentas"
      End
      Begin VB.Menu VeSep1 
         Caption         =   "-"
      End
      Begin VB.Menu VerSct 
         Caption         =   "&Subctas"
      End
      Begin VB.Menu VerSep3 
         Caption         =   "-"
      End
      Begin VB.Menu VeValSb 
         Caption         =   "&Validacion"
      End
      Begin VB.Menu VeSep2 
         Caption         =   "-"
      End
      Begin VB.Menu VeSuma 
         Caption         =   "S&umar Poliza"
      End
   End
   Begin VB.Menu Mes 
      Caption         =   "&Meses"
      Begin VB.Menu Mmes 
         Caption         =   "&Incorporacion"
         Index           =   0
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Enero"
         Index           =   1
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Febrero"
         Index           =   2
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Marzo"
         Index           =   3
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Abril"
         Index           =   4
      End
      Begin VB.Menu Mmes 
         Caption         =   "M&ayo"
         Index           =   5
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Junio"
         Index           =   6
      End
      Begin VB.Menu Mmes 
         Caption         =   "J&ulio"
         Index           =   7
      End
      Begin VB.Menu Mmes 
         Caption         =   "A&gosto"
         Index           =   8
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Septiembre"
         Index           =   9
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Octubre"
         Index           =   10
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Noviembre"
         Index           =   11
      End
      Begin VB.Menu Mmes 
         Caption         =   "&Diciembre"
         Index           =   12
      End
   End
End
Attribute VB_Name = "EXCAP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim TemPOraL, Temporal1, InIPGr As Long, InIPGc As Long, LLevaT As String
Dim Zi As Integer, Rgtro_Validacion As Integer, Mess As Integer
Dim Suma_Corr As Integer
Sub aplicion()
On Error GoTo Manejador
  oper.CTA = String(6 - Len(Str(ultimo.poliza)), " ") + Str(ultimo.poliza)
  oper.descr = Trim(Text2.Text)
  oper.identi = "A"
  oper.fe = LTrim(RTrim(Text1.Text))
  oper.impte = ""
  oper.real = ""
  fin_oper = fin_oper + 1
  Put 3, fin_oper, oper
  For i = 1 To ExCp.Rows - 1
      Select Case ExCp.TextMatrix(i, 9)
         Case "B"
            oper.CTA = String(6 - Len(Str(ExCp.TextMatrix(i, 0))), " ") + Str(ExCp.TextMatrix(i, 0))
            oper.descr = ""
            oper.fe = ""
            If ExCp.TextMatrix(i, 5) = "" Then
                    impo_rte = ExCp.TextMatrix(i, 4)
                    Else
                    impo_rte = ExCp.TextMatrix(i, 5)
            End If
            oper.identi = ExCp.TextMatrix(i, 9)
            oper.impte = Str(impo_rte)
            oper.real = ExCp.TextMatrix(i, 6)
            fin_oper = fin_oper + 1
            Put 3, fin_oper, oper
         Case "C"
            oper.CTA = String(6 - Len(Str(ExCp.TextMatrix(i, 6))), " ") + Str(ExCp.TextMatrix(i, 6))
            oper.descr = Trim(ExCp.TextMatrix(i, 10))
            oper.fe = ""
            impo_rte = ExCp.TextMatrix(i, 3)
            oper.identi = ExCp.TextMatrix(i, 9)
            oper.impte = Str(impo_rte)
            oper.real = ExCp.TextMatrix(i, 1)
            fin_oper = fin_oper + 1
            Put 3, fin_oper, oper
         Case ""
            Exit For
      End Select
   Next i
   Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub
Private Sub ArGdar_Click()
   On Error GoTo INTENTOFALLIDO
   
      Select Case Rgtro_Validacion
        Case 1
        If Suma_Corr = 1 Then
            Close
            Open Arch_Oper For Random As 3 Len = Len(oper)
            fin_oper = LOF(3) / Len(oper)
            ultimo.poliza = 0
            If fin_oper <= 0 Then
                ultimo.poliza = 1
                Else
                For i = fin_oper To 1 Step -1
                    Get 3, i, oper
                    If oper.identi = "A" Then
                        ultimo.poliza = Val(oper.CTA) + 1
                        Exit For
                    End If
                Next i
            End If
            aplicion
            ExCp.Clear
            ExCp.Row = 1: ExCp.Col = 0: ExCp.TopRow = 1
            LTXT.Text = "": Text2.Text = ""
            ExCp_EnterCell
           Else
           MsgBox "Las sumas no se han verificado ", vbCritical
        End If
        Case Else
          MsgBox "Esta poliza no se puede Archivar" & Chr(13) & " No esta validada ", vbCritical
    End Select

Exit Sub

INTENTOFALLIDO:

 MsgBox "NO SE ELIGIO EL MES EN QUE SE DEBE APLICAR LA POLIZA" & Chr(13) & "INTENTE DE NUEVO", vbCritical
 
End Sub

Private Sub ArSal_Click()
   Close
   Unload Me
End Sub

Private Sub EdCop_Click()
 Dim Temporal1
 Clipboard.Clear
   difer = ExCp.RowSel - ExCp.Row
   For i = ExCp.Row To ExCp.RowSel
      
      For F = ExCp.Col To ExCp.ColSel
            Temporal1 = Temporal1 + ExCp.TextMatrix(i, F)
            If F < ExCp.ColSel Then
                Temporal1 = Temporal1 & Chr(9)
            End If
      Next F
      Temporal1 = Temporal1 & Chr(13) & Chr(10)
      
   Next i
    Clipboard.SetText Temporal1
End Sub


Private Sub EDDes_Click()
On Error GoTo Manejador
  Dim DeAqui As Integer, RetornoCarro As Long, InicioCopia As Long
    TemPOraL = ""
    RetornoCarro = InIPGc
    InicioCopia = InIPGr
    ExCp.Row = InicioCopia: ExCp.Col = RetornoCarro
    
    If Temporal1 <> "" Then
        Clipboard.Clear
        DeAqui = 1
        For i = 1 To Len(Temporal1)
            Select Case Mid(Temporal1, i, 1)
                Case Chr(9)
                    LTXT.Text = Mid(Temporal1, DeAqui, (i - DeAqui))
                    TemPOraL = TemPOraL + LTXT.Text & Chr(9)
                    ExCp.Text = Mid(Temporal1, DeAqui, (i - DeAqui))
                    ExCp.Col = ExCp.Col + 1
                    DeAqui = i + 1
                Case Chr(13)
                    LTXT.Text = Mid(Temporal1, DeAqui, (i - DeAqui))
                    TemPOraL = TemPOraL + LTXT.Text & Chr(13)
                    ExCp.Text = Mid(Temporal1, DeAqui, (i - DeAqui))
                    If (ExCp.Rows - 1) <= ExCp.Row Then ExCp.Rows = ExCp.Rows + 100:
                    ExCp.Row = ExCp.Row + 1
                    DeAqui = i + 1
                Case Chr(10)
                    TemPOraL = TemPOraL & Chr(10)
                    ExCp.Col = RetornoCarro
                    DeAqui = i + 1
                Case Else
                    Rem nada
            End Select
         Next i
        ExCp.Row = InicioCopia: ExCp.Col = RetornoCarro
     End If
    Clipboard.Clear
    
    Exit Sub
Manejador:
    MsgBox (Err.Description)
End Sub
Sub SumaTT1()
On Error GoTo Manejador
    Dim DtRf As Integer
    Rem Suma parcial ***************
    Su_ma.Parcial = 0: Su_ma.Debe = 0: Su_ma.Haber = 0
    For WQ = 1 To ExCp.Rows - 1
        
        If ExCp.TextMatrix(WQ, 9) = "C" Then
           Do Until ExCp.TextMatrix(WQ, 9) <> "C"
                DtRf = ExCp.TextMatrix(WQ, 7)
                
                    If (IsNumeric(ExCp.TextMatrix(WQ, 3))) Then
                        Rgtro_Validacion = 1
                        ExCp.TextMatrix(WQ, 3) = Format(ExCp.TextMatrix(WQ, 3), z1)
                        Su_ma.Parcial = Su_ma.Parcial + ExCp.TextMatrix(WQ, 3)
                        ExCp.TextMatrix(WQ, 3) = Format(ExCp.TextMatrix(WQ, 3), z1)
                    End If
              WQ = WQ + 1
            Loop
            
           If Su_ma.Parcial >= 0 Then
              ExCp.TextMatrix(DtRf, 5) = ""
              ExCp.TextMatrix(DtRf, 4) = Format(Su_ma.Parcial, z1)
              Su_ma.Parcial = 0
              Else
              ExCp.TextMatrix(DtRf, 4) = ""
              ExCp.TextMatrix(DtRf, 5) = Format(Su_ma.Parcial, z1)
              Su_ma.Parcial = 0
              
          End If
       End If
       If ExCp.TextMatrix(WQ, 9) = "" Then Exit For
   Next WQ
   
   Exit Sub
Manejador:
   MsgBox (Err.Description)
End Sub
Sub Suma_poliza()
    On Error GoTo Manejador
    For WQ = 1 To ExCp.Rows - 1
         If IsNumeric(ExCp.TextMatrix(WQ, 4)) Then
                    Su_ma.Debe = Su_ma.Debe + (ExCp.TextMatrix(WQ, 4))
                    ExCp.TextMatrix(WQ, 4) = Format(ExCp.TextMatrix(WQ, 4), z1)
           End If
           If IsNumeric(ExCp.TextMatrix(WQ, 5)) Then
                    Su_ma.Haber = Su_ma.Haber + (ExCp.TextMatrix(WQ, 5))
                    ExCp.TextMatrix(WQ, 5) = Format(ExCp.TextMatrix(WQ, 5), z1)
           End If
           If (ExCp.TextMatrix(WQ, 0) = "") And (ExCp.TextMatrix(WQ, 1) = "") Then
               If WQ > 21 Then ExCp.TopRow = WQ - 19
               ExCp.TextMatrix(WQ, 4) = Format(Su_ma.Debe, z1)
               ExCp.TextMatrix(WQ, 5) = Format(Su_ma.Haber, z1)
               If (Su_ma.Debe + Su_ma.Haber) <> 0 Then
                    Diferencia_Sumas = (Su_ma.Debe + Su_ma.Haber)
                    MsgBox "Las sumas no son iguales complete la poliza" & Chr(13) & _
                    "la diferencia es: " + Format(Diferencia_Sumas, z1), vbCritical
                    Suma_Corr = 0
                    Else
                    MsgBox "Las sumas iguales" & Chr(13) & _
                    "Cualquier tecla continuar" + Format(Diferencia_Sumas, z1), vbCritical
                    Suma_Corr = 1
               End If
               ExCp.RemoveItem WQ: ExCp.Rows = ExCp.Rows + 1
               Exit For
           End If
    Next WQ
    
    Exit Sub
    
Manejador:
    MsgBox (Err.Description)
End Sub

Private Sub EdElim_Click()
   For w1 = ExCp.Row To ExCp.RowSel
            ExCp.RemoveItem ExCp.Row
   Next w1
   SumaTT1
End Sub

Private Sub EdPGr_Click()
On Error GoTo error:
    Dim texto As String
    Dim DeAqui As Integer
    Dim RetornoCarro As Long
    Dim InicioCopia As Long
    
    Clipboard.SetText Clipboard.GetText + Temporal1
 
    If Text2.Text = "" Then
        Text2.Text = UCase(InputBox("No existe redaccion para esta poliza ", "Captura por otros medios"))
    End If
    
    texto = Clipboard.GetText(vbCFText)
    
    RetornoCarro = ExCp.Col
    InicioCopia = ExCp.Row
    
    DeAqui = InicioCopia
    
    InIPGr = InicioCopia
    InIPGc = RetornoCarro

    If texto <> "" Then
      DeAqui = 1
            For i = 1 To Len(Clipboard.GetText(vbCFText))
                Select Case Mid(texto, i, 1)
                    Case Chr(9)
                      LTXT.Text = Mid(texto, DeAqui, (i - DeAqui))
                      Temporal1 = Temporal1 + ExCp.TextMatrix(ExCp.Row, ExCp.Col) & Chr(9)
                      ExCp.Text = Mid(texto, DeAqui, (i - DeAqui))
                      ExCp.Col = ExCp.Col + 1
                      DeAqui = i + 1
                    Case Chr(13)
                      Temporal1 = Temporal1 + ExCp.TextMatrix(ExCp.Row, ExCp.Col) & Chr(13)
                      LTXT.Text = Mid(texto, DeAqui, (i - DeAqui))
                      ExCp.Text = Mid(texto, DeAqui, (i - DeAqui))
                      If (ExCp.Rows - 1) <= ExCp.Row Then ExCp.Rows = ExCp.Rows + 100:
                      ExCp.Row = ExCp.Row + 1
                      ExCp.TopRow = 1
                      DeAqui = i + 1
                    Case Chr(10)
                      Temporal1 = Temporal1 & Chr(10)
                      ExCp.Col = RetornoCarro
                      DeAqui = i + 1
                    Case Else
                      Rem nada
                End Select
             Next i
        ExCp.Col = RetornoCarro
    End If
 
    If ExCp.Row > 21 Then ExCp.TopRow = ExCp.Row - 19
 
    Temporal1 = ""
    Clipboard.Clear
    
Exit Sub

error:

    Temporal1 = ""
    Clipboard.Clear
    MsgBox (Err.Description)
    Exit Sub

End Sub

Sub Ver_Rdccion()
   On Error GoTo Manejador
   For i = 1 To ExCp.Rows - 1
     If IsNumeric(ExCp.TextMatrix(i, 1)) Then
        If ExCp.TextMatrix(i, 10) = "" Then
          ExCp.TextMatrix(i, 10) = Trim(Text2.Text)
        End If
     End If
     If ExCp.TextMatrix(i, 0) = "" And ExCp.TextMatrix(i, 1) = "" Then
          Exit For
     End If
 Next i
 
 Exit Sub
 
Manejador:
 MsgBox (Err.Description)
End Sub
Private Sub ExCp_EnterCell()
    ExCp.CellBackColor = vbYellow
    valcelant = ExCp.Text
    LTXT.Text = valcelant
End Sub

Private Sub ExCp_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
            Case vbKeyDelete
               For Q = ExCp.Row To ExCp.RowSel
                 For W = ExCp.Col To ExCp.ColSel
                    ExCp.TextMatrix(Q, W) = ""
                 Next W
               Next Q
                LTXT.Text = ExCp.Text
            Case vbKeyF2
                If ExCp.Text <> "" Then valcelant = ExCp.Text
                LTXT.Text = LTrim(RTrim(ExCp.Text))
                LTXT.SetFocus
       End Select

End Sub

Private Sub ExCp_KeyPress(KeyAscii As Integer)
    valcelant = ExCp.Text
    LTXT.Text = Chr(KeyAscii)
    LTXT.SetFocus
End Sub

Private Sub ExCp_LeaveCell()
   ExCp.CellBackColor = vbWhite
End Sub

Private Sub ExCp_RowColChange()
    On Error GoTo Manejador
    If (ExCp.TextMatrix(ExCp.Row, 9) = "B") Then
           trscta.refer = ExCp.Row
        If IsNumeric(ExCp.TextMatrix(ExCp.Row, 7)) Then
           trcta.inicia = ExCp.TextMatrix(ExCp.Row, 7)
           trcta.termina = ExCp.TextMatrix(ExCp.Row, 8)
           
        End If
           
     End If
     If (ExCp.TextMatrix(ExCp.Row, 9) = "C") Then
            c_ambiar = 0
       If (ExCp.TextMatrix(ExCp.Row, 7) <> "") Then
            c_ambiar = 0
            trscta.refer = ExCp.TextMatrix(ExCp.Row, 7)
            trcta.inicia = ExCp.TextMatrix(trscta.refer, 7)
            trcta.termina = ExCp.TextMatrix(trscta.refer, 8)
            If (ExCp.TextMatrix(ExCp.Row, 3) <> "") Then c_ambiar = 1
            Else
            c_ambiar = 0
       End If
     End If
    
     If ExCp.Text <> "" Then valcelant = ExCp.Text
     LTXT.Text = ExCp.Text
Exit Sub

Manejador:
MsgBox (Err.Description)

End Sub

Private Sub Form_Load()
    On Error GoTo Manejador
    Text1.Text = 1
    Mess = 1: Text2.Text = ""
    Label2.Caption = "de Enero de " + Trim(Datos.a_o)
    EXCAP.Caption = EXCAP.Caption + " " + Trim(Datos.D1)
    Rgtro_Validacion = 0
    ExCp.Rows = 1: ExCp.Cols = 11: ExCp.Row = 0: ExCp.FixedCols = 0
    ExCp.Col = 0: ExCp.ColWidth(0) = 800: ExCp.CellAlignment = 4: ExCp.Text = "Cuenta": ExCp.CellFontBold = True
    ExCp.Col = 1: ExCp.ColWidth(1) = 800:  ExCp.CellAlignment = 4: ExCp.Text = "SubCta": ExCp.CellFontBold = True
    ExCp.Col = 2: ExCp.ColWidth(2) = 3350:  ExCp.CellAlignment = 4: ExCp.Text = "Nombre": ExCp.CellFontBold = True
    ExCp.Col = 3: ExCp.ColWidth(3) = 1200:  ExCp.CellAlignment = 4: ExCp.Text = "Parcial": ExCp.CellFontBold = True
    ExCp.Col = 4: ExCp.ColWidth(4) = 1100:  ExCp.CellAlignment = 4: ExCp.Text = "Debe": ExCp.CellFontBold = True
    ExCp.Col = 5: ExCp.ColWidth(5) = 1100:  ExCp.CellAlignment = 4: ExCp.Text = "Haber": ExCp.CellFontBold = True
    ExCp.Col = 6: ExCp.ColWidth(6) = 80
    ExCp.Col = 7: ExCp.ColWidth(7) = 80
    ExCp.Col = 8: ExCp.ColWidth(8) = 80
    ExCp.Col = 9: ExCp.ColWidth(9) = 80
    ExCp.Col = 10: ExCp.ColWidth(10) = 3200: ExCp.CellAlignment = 4:
    ExCp.Text = "REDACCION": ExCp.CellFontBold = True: ExCp.CellBackColor = vbWhite
    ExCp.Rows = 100: EXCAP.Width = 11870 + 850
    ExCp.Row = 1: ExCp.Col = 0
    
    ExCp.ColAlignment(10) = 0
Exit Sub
Manejador:
    MsgBox (Err.Description)

End Sub

Private Sub Form_Resize()
  If EXCAP.WindowState <> 1 Then
     ExCp.Height = EXCAP.ScaleHeight - 1500
     ExCp.Width = EXCAP.ScaleWidth - 400
  End If
End Sub

Private Sub LTXT_Change()
    ExCp.Text = LTXT.Text
End Sub

Private Sub LTXT_KeyPress(KeyAscii As Integer)
  On Error GoTo Manejador
  If LTXT.Text <> "" Then
    Select Case KeyAscii
       Case 13
            Select Case ExCp.Col
               Case 0
                  
                  If IsNumeric(LTXT.Text) Then
                     
                     ExCp.Text = LTXT.Text
                     valcelant = LTXT.Text
                     ENTRCTA
                     
                     Else
                     MsgBox "SOLO SE ACEPTAN VALORES NUMERICOS", vbCritical, "CAPTURA POR OTROS PROGRAMAS"
                  End If
               Case 1
                  If IsNumeric(LTXT.Text) Then
                     ExCp.Text = LTXT.Text
                     Esp_scta
                     Else
                     MsgBox "SOLO SE ACEPTAN VALORES NUMERICOS", vbCritical, "CAPTURA POR OTROS PROGRAMAS"
                  End If
               Case 2
                    If IsNumeric(ExCp.TextMatrix(ExCp.Row, 0)) Then
                        MsgBox "SE TRATA DE UNA CUENTA " & Chr(13) & "Y NO SE PUEDE MODIFICAR EL NOMBRE", vbCritical
                        ExCp.Text = valcelant
                    Else
                      Rem NADA
                        If trscta.donde > 0 Then
                            Close 3
                            Open "CATAUX" For Random As 3 Len = Len(CATAUX)
                            Get 3, trscta.donde, CATAUX
                            
                            CATAUX.C1 = ExCp.TextMatrix(ExCp.Row, 1)
                            CATAUX.C2 = LTrim(UCase(LTXT.Text))
                            
                            Put 3, trscta.donde, CATAUX
                            ExCp.Text = LTrim(UCase(LTXT.Text))
                            
                            Get 3, trscta.donde, CATAUX
                            
                            trscta.refer = ExCp.TextMatrix(ExCp.Row, 7)
                            trscta.num = CATAUX.C1
                            trscta.nombre = CATAUX.C2
                            Mta_Sbcta
                            Rem mostrar_scta
                            ultimo.num = 0
                            ExCp.Col = 3
                        Else
                            CATAUX.C1 = ExCp.TextMatrix(ExCp.Row, 1)
                            CATAUX.C2 = UCase(LTrim(RTrim(LTXT.Text)))
                            Put 3, ultimo.ubi, CATAUX
                            Select Case trcta.num
                            Rem trcta.num = CATMAY.B1
                            Case 1103
                                Put 3, (ultimo.ubi + 400), CATAUX
                                Put 3, (ultimo.ubi + 800), CATAUX
                            Case 1104
                                Put 3, (ultimo.ubi - 400), CATAUX
                                Put 3, (ultimo.ubi + 800), CATAUX
                            Case 1105
                                Put 3, (ultimo.ubi - 400), CATAUX
                                Put 3, (ultimo.ubi - 800), CATAUX
                            Case Else
                                Rem  NADA
                            End Select
                            ExCp.Text = LTrim(UCase(LTXT.Text))
                            Get 3, ultimo.ubi, CATAUX
                            trscta.num = CATAUX.C1
                            trscta.nombre = CATAUX.C2
                            trscta.donde = ultimo.ubi
                            Mta_Sbcta
                            Rem mostr_scta
                            ultimo.num = 0
                            ExCp.Col = 3
                        End If
                        Close 3
                    End If
                  
               Case 3
                If IsNumeric(LTXT.Text) Then
                     ExCp.Text = Format(LTXT.Text, z1)
                     SumaTT1
                     ExCp.Row = ExCp.Row + 1: ExCp.Col = 1
                     Else
                     MsgBox "SOLO SE ACEPTAN VALORES NUMERICOS", vbCritical, "CAPTURA POR OTROS PROGRAMAS"
                  End If
            End Select
       Case 27
            LTXT.Text = ""
            LTXT.Text = valcelant
            ExCp.Text = valcelant
            ExCp.SetFocus
    End Select
  End If
Exit Sub

Manejador:

    MsgBox (Err.Description)
  
End Sub
Sub AGrNva()
On Error GoTo Manejador
    If ExCp.TextMatrix(ExCp.Row, 1) = "" Then
       MsgBox "No existe numero de subcuenta"
       LTXT.Text = ""
       ExCp.Col = 1
    Else
       If trscta.donde > 0 Then
          Close 3
          Open "CATAUX" For Random As 3 Len = Len(CATAUX)
          Rem Get 3, trscta.donde, CATAUX
          Get 3, trscta.donde, CATAUX
          CATAUX.C1 = ExCp.TextMatrix(ExCp.Row, 1)
          CATAUX.C2 = LTrim(UCase(LTXT.Text))
          Put 3, trscta.donde, CATAUX
          ExCp.Text = LTrim(UCase(LTXT.Text))
          Get 3, trscta.donde, CATAUX
          trscta.refer = ExCp.TextMatrix(ExCp.Row, 7)
          trscta.num = CATAUX.C1
          trscta.nombre = LTrim(UCase(LTXT.Text))
          '******************* mostrar_scta **************************
          ultimo.num = 0
          Else
          CATAUX.C1 = ExCp.TextMatrix(ExCp.Row, 1)
          CATAUX.C2 = UCase(LTrim(RTrim(LTXT.Text)))
          Put 3, ultimo.ubi, CATAUX
          ExCp.Text = LTrim(UCase(LTXT.Text))
          Get 3, ultimo.ubi, CATAUX
          trscta.num = CATAUX.C1
          trscta.nombre = UCase(LTXT.Text)
          trscta.donde = ultimo.ubi
          '***************** mostrar_scta ****************************
          ultimo.num = 0
       End If
       Close 3
 End If
Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub
Sub Esp_scta()
  On Error GoTo Manejador
     Rem ********************************************************
     Select Case ExCp.TextMatrix(ExCp.Row - 1, 9)
          Case "B"
                trscta.refer = ExCp.Row - 1
                trcta.inicia = ExCp.TextMatrix(trscta.refer, 7)
                trcta.termina = ExCp.TextMatrix(trscta.refer, 8)
          Case "C"
                trscta.refer = ExCp.TextMatrix(ExCp.Row - 1, 7)
                trcta.inicia = ExCp.TextMatrix(trscta.refer, 7)
                trcta.termina = ExCp.TextMatrix(trscta.refer, 8)
      End Select
     Rem **********************************************************
     If trcta.inicia <= 0 Then
        MsgBox "Verifique La cuenta "
        ExCp.TextMatrix(ExCp.Row, 1) = ""
        ExCp.Col = 1
     End If
     
        If ExCp.TextMatrix(ExCp.Row, 0) <> "" Then
            'nada porque se trata de una cuenta
        Else
            If ExCp.TextMatrix(ExCp.Row, 3) <> "" Then
               valcelant = ExCp.TextMatrix(ExCp.Row, 3)
               ExCp.TextMatrix(ExCp.Row, 3) = ""
               SumaTT1
        End If
        
        Close 3: Open "CATAUX" For Random As #3 Len = Len(CATAUX)
        Dm = LOF(3) / Len(CATAUX)
      
      Rem ************** UBICAR ESPACIO VACIO  **********************
        For r = trcta.inicia To trcta.termina: Get 3, r, CATAUX
            califica = Val(CATAUX.C1)
            If califica = 0 Then
               ultimo.ubi = r
               Exit For
               Else
               ultimo.num = Val(CATAUX.C1)
               ultimo.ubi = r:
            End If
        Next r
       Rem **************** BUSCA LA SUBCTA  *************************
       
       For r = trcta.inicia To trcta.termina: Get 3, r, CATAUX
              If Val(CATAUX.C1) = ExCp.Text Then
              Rem califica = Val(CATAUX.C1)
              trscta.num = CATAUX.C1
              trscta.nombre = CATAUX.C2
              trscta.donde = r
              Mta_Sbcta
              ultimo.num = 0
              Close 3
              Exit Sub
                  
              End If
       Next r
            If ultimo.ubi = 0 Then
                MsgBox "Ya no existe espacio para este auxiliar ", vbCritical + vbDefaultButton1
                Exit Sub
            End If
            If (ultimo.num > 0) Or (califica = 0) Then
                    
                    mensaje = "El último número usado es " + Str(ultimo.num) + " el próximo seria " + Str(ultimo.num + 1) & (Chr(13) + Chr$(10)) + "Desea usar el " + LTXT.Text
                    
                    If ExCp.Text <> (ultimo.num + 1) Then
                        respuesta = MsgBox(mensaje, vbYesNoCancel + vbCritical + vbDefaultButton2, "Captura de datos")
                        If respuesta = vbCancel Then
                            Exit Sub
                        End If
                        If respuesta = vbYes Then
                            Dim altaSubcuenta As String
                        
                            trscta.donde = 0
                            ExCp.Text = LTXT.Text
                            trscta.num = ExCp.Text
                            ExCp.Col = ExCp.Col + 1
                            
                            altaSubcuenta = InputBox("Por favor, ingrese el nombre del nuevo Auxiliar:", "Alta de Auxiliar")
                            
                            If altaSubcuenta = "" Or altaSubcuenta = Empty Then
                                MsgBox ("No puedo guardar un Auxliar vacio, se interrumpio la operación")
                                Exit Sub
                            End If

                            LTXT.Text = altaSubcuenta
                        Else
                            LTXT.Text = ultimo.num + 1
                            ExCp.Text = LTXT.Text
                            trscta.num = ExCp.Text
                        End If

                    Else
                           ExCp.Col = ExCp.Col + 1
                           LTXT.Text = ""
                           ExCp.Text = ""
                           trscta.donde = 0
                    End If
                End If
                
            End If
            Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub
Sub Mta_Sbcta()
  ExCp.TextMatrix(ExCp.Row, 0) = ""
  ExCp.TextMatrix(ExCp.Row, 1) = trscta.num
  ExCp.TextMatrix(ExCp.Row, 2) = " " + trscta.nombre
  ExCp.TextMatrix(ExCp.Row, 4) = ""
  ExCp.TextMatrix(ExCp.Row, 5) = ""
  ExCp.TextMatrix(ExCp.Row, 6) = trscta.donde
  ExCp.TextMatrix(ExCp.Row, 7) = trscta.refer
  ExCp.TextMatrix(ExCp.Row, 9) = "C"
  Rem If ultimo.TipoCap = 1 Then ExCp.TextMatrix(ExCp.Row, 10) = ultimo.redaccion
  ExCp.Col = 3
  
End Sub
Private Sub LTXT_LostFocus()
    LTXT_KeyPress 13
End Sub
Sub ENT_SCTA()
  On Error GoTo Manejador
    Dim NoEncontrada As Integer, SubIni As Integer, SubFin As Integer
     Close 3: Open "CATAUX" For Random As #3 Len = Len(CATAUX)
     Dm = LOF(3) / Len(CATAUX)
     NoEncontrada = 0
     If ExCp.TextMatrix(ExCp.Row - 1, 9) = "B" Then
           SubIni = ExCp.TextMatrix(ExCp.Row - 1, 7)
           SubFin = ExCp.TextMatrix(ExCp.Row - 1, 8)
           RefTR = ExCp.Row - 1
           Else
           RefTR = ExCp.TextMatrix(ExCp.Row - 1, 7)
           SubIni = ExCp.TextMatrix(RefTR, 7)
           SubFin = ExCp.TextMatrix(RefTR, 8)
     End If
     For Y1 = SubIni To SubFin: Get 2, Y1, CATAUX
           
         If Val(CATAUX.C1) = LTXT.Text Then
            
            ExCp.TextMatrix(ExCp.Row, 1) = Val(CATAUX.C1)
            ExCp.TextMatrix(ExCp.Row, 2) = Trim(CATAUX.C2)
            ExCp.TextMatrix(ExCp.Row, 7) = RefTR
            ExCp.TextMatrix(ExCp.Row, 9) = "C"
            ExCp.SetFocus
            NoEncontrada = 1
            Exit For
          End If
     Next Y1
     Rem ENT_SCTA
     
     Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub
Sub ENTRCTA()
  On Error GoTo Manejador
  Rem If (ExCp.Row > 1) Or (ExCp.TextMatrix(ExCp.Row, 8) = "") Then
     
     Close 2: Open "CATMAY" For Random As #2 Len = Len(CATMAY)
     cm = LOF(2) / Len(CATMAY)
     NoEncontrada = 0
     For Y1 = 1 To cm: Get 2, Y1, CATMAY
                If Val(CATMAY.B1) = LTXT.Text Then
                  trcta.inicia = Y1: trcta.num = LTXT
                  ExCp.TextMatrix(ExCp.Row, 0) = Val(CATMAY.B1)
                  ExCp.TextMatrix(ExCp.Row, 2) = Trim(CATMAY.B2)
                  ExCp.TextMatrix(ExCp.Row, 6) = Y1
                  ExCp.TextMatrix(ExCp.Row, 7) = Val(CATMAY.B4)
                  ExCp.TextMatrix(ExCp.Row, 8) = Val(CATMAY.B5)
                  trcta.inicia = ExCp.TextMatrix(ExCp.Row, 7)
                  trcta.termina = ExCp.TextMatrix(ExCp.Row, 8)
                  ExCp.TextMatrix(ExCp.Row, 9) = "B"
                  ExCp.TextMatrix(ExCp.Row, 10) = ""
                  If ExCp.TextMatrix(ExCp.Row, 7) = 0 Then
                        ExCp.TextMatrix(ExCp.Row, 7) = ""
                        ExCp.TextMatrix(ExCp.Row, 8) = ""
                  End If
                  Rem ExCp.SetFocus
                  NoEncontrada = 1
                  If IsNumeric(ExCp.TextMatrix(ExCp.Row, 7)) Then
                          ExCp.Row = ExCp.Row + 1: ExCp.Col = ExCp.Col + 1
                          
                          Else
                          ExCp.Col = 4
                  End If
                  Exit For
                  
                End If
     Next Y1
     If NoEncontrada = 0 Then
          MsgBox "La Cuenta no existe " + ExCp.TextMatrix(ExCp.Row, 0) + ExCp.TextMatrix(ExCp.Row, 2), vbCritical
          Rem ExCp.Col = 0: LTXT.Text = valcelant: ExCp.Text = valcela
          ExCp.RemoveItem ExCp.Row: Zi = Zi - 1: ExCp.Rows = ExCp.Rows + 1
          Do Until ExCp.TextMatrix(ExCp.Row, 1) = ""
            ExCp.RemoveItem ExCp.Row: Zi = Zi - 1: ExCp.Rows = ExCp.Rows + 1
          Loop
          
     End If
  Rem End If
  Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub

Private Sub Mmes_Click(Index As Integer)
  On Error GoTo Manejador
    Close
    Open "Datos" For Random As 1 Len = Len(Datos)
    Get 1, 1, Datos
    Arch_Oper = Trim(Datos.No_arch)
    
    Select Case Index
        Case 0
         Mess = 13
         Label2.Caption = "de " + Trim(Mm(Mess)) + " de " + Trim(Datos.a_o)
         Arch_Oper = Trim(Datos.No_arch) + "13"
         
        Case 1 To 9
         Mess = Index
         Label2.Caption = "de " + Trim(Mm(Mess)) + " de " + Trim(Datos.a_o)
         Arch_Oper = Trim(Datos.No_arch) + "0" + Trim(Str(Mess))
         
        Case 10 To 12
         Mess = Index
         Label2.Caption = "de " + Trim(Mm(Mess)) + " de " + Trim(Datos.a_o)
         Arch_Oper = Trim(Datos.No_arch) + Trim(Str(Mess))
         
    End Select
    Close
    Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub

Private Sub Text1_GotFocus()
    valcelant = Text1.Text
    'SendKeys "{end}"
End Sub


Private Sub Text1_KeyPress(KeyAscii As Integer)
  Select Case 13
  Case 13
    If IsNumeric(Text1.Text) Then
       If (Text1.Text < 1) Or (Text1.Text > dd(Mess)) Then
            MsgBox "dia no valido" & Chr(13) & "rectifique", vbCritical
            Text1.Text = valcelant
       End If
    End If
       Text1.Text = Format(Text1.Text, "##0")
  End Select
  
End Sub

Private Sub Text2_GotFocus()
    valcelant = Text2.Text
    'SendKeys "{end}"
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
   Select Case KeyAscii
        Case 13
        Text2.Text = UCase(Text2.Text)
        ExCp.SetFocus
        Case 27
        Text2.Text = valcelant
        ExCp.SetFocus
   End Select
End Sub

Private Sub Text2_LostFocus()
    Text2_KeyPress 13
End Sub

Private Sub VeCta_Click()
  If ExCp.Col = 0 Then
      ultimo.ubi = 0
      CatalCta.Show 1
      If ultimo.ubi = 1 Then
         LTXT.Text = trcta.num
         ExCp.Col = 0: ExCp.Text = trcta.num: LTXT.Text = trcta.num
         LTXT_KeyPress 13
      End If
      
   Else
   MsgBox "Columna no valida", vbCritical
 End If
End Sub

Private Sub VerSct_Click()
On Error GoTo Manejador
   Close #1
   If trcta.inicia <= 0 Then
          MsgBox "Verifique La cuenta "
          
          Else
          ultimo.ubi = 0
          Close 3: Open "CATAUX" For Random As 3 Len = Len(CATAUX)
          Dm = LOF(3) / Len(CATAUX)
          Close 3: Open "CATAUX" For Random As 3 Len = Len(CATAUX)
          Dm = LOF(3) / Len(CATAUX)



          Load CATSUB
          CATSUB.Show 1
    End If
    If ultimo.ubi > 0 Then
     LTXT.Text = trscta.num
     ENT_SCTA
    End If
    Clipboard.Clear
    
    Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub

Private Sub VeSuma_Click()
    SumaTT1
    Suma_poliza
    ExCp.Col = 0
    ExCp.SetFocus
End Sub
Sub LocEsp(IC As Integer, FL As Integer, Rto As Integer)
    Close 3: Open "CATAUX" For Random As #3 Len = Len(CATAUX)
    Dm = LOF(3) / Len(CATAUX)
    For q1 = IC To FL: Get 3, q1, CATAUX
        If Val(CATAUX.C1) = 0 And Val(CATAUX.C3) = 0 Then
             Rto = q1
             Exit For
        End If
    Next q1
    Close 3
End Sub
Sub Valid_TT()
On Error GoTo Manejador
Dim Acto As Integer
  
  For Zi = 1 To ExCp.Rows - 1
     Acto = 3
     
     ExCp.Row = Zi: ExCp.Col = 0
     
     If ExCp.TextMatrix(Zi, 0) <> "" Then Acto = 1
     
     If ExCp.TextMatrix(Zi, 1) <> "" Then Acto = 2
     
     Select Case Acto
           Case 1
                LTXT.Text = ExCp.TextMatrix(Zi, 0)
                ' Verifica que la cuenta exista
                ENTRCTA
           Case 2
                ' Verifica que la subcuenta exista
                Califica_scta
           Case Else
           
     End Select
  
  Next Zi
  Rgtro_Validacion = 1
  
  Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub
Sub Califica_scta()
On Error GoTo Manejador
Dim Cq1 As Integer, Califica1 As Integer, Califica2 As Integer
Dim Cq2 As Integer, AplCdo As Integer, Nvo As Integer
Dim RgIni As Integer, RgFin As Integer
Dim userInput As String
'LOCALIZA ESPACIO *****************************************
   Cq2 = 0
   
   If (ExCp.TextMatrix(ExCp.Row - 1, 9) = "B") Then Cq2 = ExCp.Row - 1
   
   If (ExCp.TextMatrix(ExCp.Row - 1, 9) = "C") Then Cq2 = ExCp.TextMatrix(ExCp.Row - 1, 7)
   
   If Cq2 > 0 Then
      Cq1 = ExCp.Row: AplCdo = 0
      If IsNumeric(ExCp.TextMatrix(Cq2, 7)) Then
         RgIni = ExCp.TextMatrix(Cq2, 7)
         RgFin = ExCp.TextMatrix(Cq2, 8)
         LocEsp RgIni, RgFin, Nvo
         Do Until ExCp.TextMatrix(Cq1, 1) = ""
            Califica1 = ExCp.TextMatrix(Cq1, 1)
            Close 3: Open "CATAUX" For Random As #3 Len = Len(CATAUX)
            Dm = LOF(3) / Len(CATAUX)
            For WQ = RgIni To RgFin: Get 3, WQ, CATAUX
                Califica2 = Val(CATAUX.C1)
                If Califica2 = Califica1 Then
                    AplCdo = 1
                    ExCp.Col = 2: ExCp.Text = Trim(CATAUX.C2)
                    ExCp.Col = 6: ExCp.Text = WQ
                    ExCp.Col = 7: ExCp.Text = Cq2
                    ExCp.Col = 9: ExCp.Text = "C"
                    Exit For
                End If
            Next WQ
             If AplCdo = 0 Then
                    CATAUX.C1 = Str(Califica1)
                    ExCp.Col = 2
                    
                    Rem Código añadido por Fabian Cruz
                    Rem Pregunta si quieres añadir una subcuenta
Retorno:
                    If ExCp.Text = "" Then
                        userInput = InputBox("Por favor, ingrese el nombre del nuevo Auxiliar para:" & Chr(13) & ExCp.TextMatrix(ExCp.Row, 1), "Captura de Costos")
                         On vbCancel GoTo SIGUE
SIGUE:
                        
                        Debug.Print vbOK; vbCancel: Stop
                        If userInput = "" Then
                            MsgBox ("Lo siento no puedo guardar un auxiliar en blanco, se abortará la operación.")
                            GoTo Retorno
                            ExCp.Clear
                        Else
                            CATAUX.C2 = LTrim(userInput)
                            CATAUX.C3 = ""
                            CATAUX.C4 = "": CATAUX.C5 = ""
                            Put 3, Nvo, CATAUX
                            MsgBox ("Se creo un nuevo auxiliar")
                            ExCp.TextMatrix(ExCp.Row, 2) = userInput
                        End If
                    End If
                    

                    Select Case trcta.num
                        Rem trcta.num = CATMAY.B1
                        Case 1103
                            Put 3, (Nvo + 400), CATAUX
                            Put 3, (Nvo + 800), CATAUX
                        Case 1104
                            Put 3, (Nvo - 400), CATAUX
                            Put 3, (Nvo + 400), CATAUX
                        Case 1105
                            Put 3, (Nvo - 400), CATAUX
                            Put 3, (Nvo - 800), CATAUX
                         Case Else
                            Rem  NADA
                    End Select
                    ExCp.Col = 6: ExCp.Text = Nvo: LocEsp RgIni, RgFin, Nvo: Rem Nvo = Nvo + 1
                    ExCp.Col = 7: ExCp.Text = Cq2
                    ExCp.Col = 9: ExCp.Text = "C"
             End If
             Cq1 = Cq1 + 1: ExCp.Row = Cq1
         Loop
         Else
         ExCp.Col = 0
         ExCp.RemoveItem ExCp.Row
         Zi = Zi - 1
         ExCp.Rows = ExCp.Rows + 1
   End If
 End If
 
 Exit Sub

Manejador:
    MsgBox (Err.Description)
  
End Sub

Private Sub VeValSb_Click()
   Valid_TT
   
   Ver_Rdccion
   
   revision
End Sub
Private Sub revision()
    Dim i As Integer
    Dim j As Integer
    Dim isEmptyRow As Boolean
    
    For i = 1 To ExCp.Rows - 1
        If (ExCp.TextMatrix(i, 2)) <> "" Then
            ultimaFila = i
        End If
    Next i

    For j = 1 To ultimaFila
        If (ExCp.TextMatrix(j, 2)) = "" Then
            isEmptyRow = True
        End If
    Next j

    If (isEmptyRow) Then
        MsgBox "Hay filas vacías en su plantilla. Por favor, revísela detenidamente." & Chr(13) & "La operación se abortará.", vbExclamation, "Error en la Plantilla"
        ExCp.Clear
        Exit Sub
    End If

End Sub


