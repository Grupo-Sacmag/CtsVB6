VERSION 5.00
Begin VB.Form ConvMoneda 
   Caption         =   "Convierte Número a letras"
   ClientHeight    =   4980
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5505
   LinkTopic       =   "Form1"
   ScaleHeight     =   4980
   ScaleWidth      =   5505
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      Alignment       =   1  'Right Justify
      Height          =   375
      Left            =   2400
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   840
      Width           =   2535
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   1215
      Left            =   600
      TabIndex        =   2
      Top             =   1800
      Width           =   4335
   End
   Begin VB.Label Label1 
      Caption         =   "Teclee la cantidad en numero"
      Height          =   375
      Left            =   480
      TabIndex        =   0
      Top             =   840
      Width           =   1695
   End
End
Attribute VB_Name = "ConvMoneda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim LetrVal As String
Rem ** Función que convierte una cantidad pasada como parámetro en su NOMINACION textual
Rem ** Autor: Ing. Mauricio Flores Olmos - 2000-2004
Rem ** email: mfolmos@prodigy.net.mx
Rem ** Se permite la distribución siempre que se mantenga la referencia anterior al Autor.
Rem *************************
Rem ** Forma de Uso:
Rem ** Abra la hoja de Cálculo de OpenOffice.org
Rem ** Vaya al menu Herramientas y luego a Macro
Rem ** Presione el botón Nuevo
Rem ** Le aparecerá el editor de StarBasic, elimine las lineas de código que aparecen
Rem ** Luego elija el botón "Insertar texto fuente" de la barra de herramientas (icono de carpeta gris con flecha)
Rem ** Presione el botón "Compilar" de la misma barra, si no marca ningun error, significa que
Rem ** la macro la insertó correctamente.
Rem ** Ahora ya se puede usar la macro en la hoja de calculo (y probablemente en otras partes de OpenOffice)
Rem ** Elija el menú "Archivo" y luego "Cerrar"
Rem ** Ahora probemos la macro de dos formas:
Rem ** 1.- Teclee un valor en alguna celda, ej. 1253.21 en la celda A1 y presione ENTER
Rem ** luego en la celda en que estemos (A2) teclee: =aletra(A1)  y presione ENTER
Rem ** aparecerá: UN MIL DOSCIENTOS CINCUENTA PESOS 21/100 M.N.
Rem ** 2.- Teclee lo sigueinte en una celda (Ej. C1): =aletra(563.88)  y presione ENTER
Rem ** aparecerá: QUINIENTOS SESENTA Y TRES PESOS 88/100 M. N.
Rem ** eso es todo...

Function Aletra(Rcantidad As Double) As String
Dim Rcant As String
Dim cAux As String
Dim Runi As String
Dim Rdec As String
Dim rdecs As String
Dim rcen As String
Dim riter As Integer
Dim rnum As String
Dim cDecim As String

'Runi$ , Rdec$, Rdecs$, Rcen$, Rnum$, Riter$

Rcant = ""
Runi = "      UN    DOS   TRES  CUATROCINCO SEIS  SIETE OCHO  NUEVE "
Rdec = "DIEZ      ONCE      DOCE      TRECE     CATORCE   QUINCE    DIECISEIS DIECISIETEDIECIOCHO DIECINUEVE"
rdecs = "                  VEINTE   TREINTA  CUARENTA CINCUENTASESENTA  SETENTA  OCHENTA  NOVENTA "
rcen = "            DOS   TRES  CUATRO      SEIS  SETE  OCHO  NOVE  "

Rcant = Trim(Str(Rcantidad))
If InStr(1, Rcant, ".") > 0 Then
  'cAux = Left(Rcant, InStr(1, Rcant, ".") + 2)
  cAux = cRound(Rcant, 2)
  Rcant = cAux
  If Mid(Rcant, Len(Rcant) - 1, 1) = "." Then
    Rcant = Rcant + "0"
    Rcant = Space(12 - Len(Left(Rcant, Len(Rcant) - 3))) + Rcant
  Else
    Rcant = Space(12 - Len(Left(Rcant, Len(Rcant) - 3))) + Rcant
    cDecim = Right(Rcant, 2)
  End If
Else
  cDecim = "00"
End If
rnum = Mid(Rcant, 1, 12)
Rcant = ""
If Len(rnum) < 12 Then
  rnum = Space(12 - Len(rnum)) + rnum
End If
If Val(rnum) = 0 Then
  Rcant = "CERO PESOS "
Else
  riter = 1
  While riter < 13

    If Mid(rnum, riter, 1) <> " " And Mid(rnum, riter, 1) <> "0" Then
      Select Case Mid(rnum, riter, 1)
        Case "1"
          If Mid(rnum, riter + 1, 2) = "00" Then
            Rcant = Rcant + "CIEN "
          Else
            Rcant = Rcant + "CIENTO "
          End If
        Case "5"
          Rcant = Rcant + "QUINIENTOS "
        Case Else
          Rcant = Rcant + RTrim(Mid(rcen, Val(Mid(rnum, riter, 1)) * 6 + 1, 6)) + "CIENTOS "
      End Select
    End If

    If Mid(rnum, riter + 1, 1) <> " " And Mid(rnum, riter + 1, 1) <> "0" Then
      Select Case Mid(rnum, riter + 1, 1)
        Case "1"
          Rcant = Rcant + RTrim(Mid(Rdec, Val(Mid(rnum, riter + 2, 1)) * 10 + 1, 10)) + " "
        Case "2"
          If Mid(rnum, riter + 2, 1) = "0" Then
            Rcant = Rcant + "VEINTE "
          Else
            Rcant = Rcant + "VEINTI" + RTrim(Mid(Runi, Val(Mid(rnum, riter + 2, 1)) * 6 + 1, 6)) + " "
          End If
        Case Else
          Rcant = Rcant + RTrim(Mid(rdecs, Val(Mid(rnum, riter + 1, 1)) * 9 + 1, 9))
          If Mid(rnum, riter + 2, 1) > "0" Then
            Rcant = Rcant + " Y " + RTrim(Mid(Runi, Val(Mid(rnum, riter + 2, 1)) * 6 + 1, 6)) + " "
          Else
            Rcant = Rcant + " "
          End If
      End Select
    End If

    If Mid(rnum, riter + 2, 1) <> " " And Mid(rnum, riter + 1, 1) < "1" And Mid(rnum, riter + 1, 2) <> "00" Then
      Rcant = Rcant + RTrim(Mid(Runi, Val(Mid(rnum, riter + 2, 1)) * 6 + 1, 6)) + " "
    End If

    Select Case riter
      Case 1
        If Mid(rnum, 1, 3) <> Space(3) And Mid(rnum, 1, 3) <> "000" Then
          Rcant = Rcant + "MIL "
        End If
      Case 4
        If Mid(rnum, 1, 6) <> Space(6) And Mid(rnum, 1, 6) <> "000000" Then
          If Mid(rnum, 1, 6) <> Space(5) + "1" Then
            Rcant = Rcant + "MILLONES "
          Else
            Rcant = Rcant + "MILLON "
          End If
        End If
      Case 7
        If Mid(rnum, 1, 9) <> Space(9) And Mid(rnum, 7, 3) <> "000" Then
          Rcant = Rcant + "MIL "
        End If
    End Select
    riter = riter + 3
  Wend

  If rnum = Space(11) + "1" Then
    Rcant = Rcant + "PESO "
  Else
    If Mid(rnum, 7, 6) = "000000" Then
      Rcant = Rcant + "DE PESOS "
    Else
      Rcant = Rcant + "PESOS "
    End If
  End If
End If

Rcant = LTrim(RTrim((Rcant + cDecim + "/100 M. N.")))
Aletra = Rcant
LetrVal = Rcant
End Function

Function cRound(ByVal cVal, ByVal nDec) As String
Dim cAux, cRet As String
Dim nI, nPos, nAcum, nCurVal, nNextVal As Integer
    nAcum = 0
    nCurVal = 0
    nNextVal = 0
    cRet = ""
    nPos = InStr(1, cVal, ".")
    If nPos = 0 Then
        'cAux = Padc("", nDec, "0")
        cRet = cVal + "." + "00"
    Else
        cAux = Right(cVal, Len(cVal) - nPos)
        If Len(cAux) > nDec Then
            nPos = Len(cAux) - 1
            For nI = nPos To nDec Step -1
                nCurVal = Int(Val(Mid(cAux, nI + 1, 1)))
                nNextVal = Int(Val(Mid(cAux, nI, 1)))
                If nCurVal < 5 Then
                    nAcum = nNextVal
                Else
                    nAcum = nNextVal + 1
                End If
                cRet = Mid(cAux, 1, nI - 1) + Trim(Str(nAcum))
            Next
            nPos = InStr(1, cVal, ".")
            cRet = Left(cVal, nPos) + cRet
        Else
            nAcum = nDec - Len(Right(cVal, Len(cVal) - nPos))
            cRet = cVal
            For nI = 1 To nAcum
                cRet = cRet + "0"
            Next
        End If
    End If

    cRound = cRet
End Function


Private Sub Form_Load()
   LetrVal = ""
   Text1.Text = ""
   Label2.Caption = ""
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
       Case 13
          If IsNumeric(Text1.Text) Then
            Aletra Text1.Text
            Text1.Text = Format(Text1.Text, "#,##0.00")
            Label2.Caption = LetrVal
          End If
    End Select
    
End Sub
