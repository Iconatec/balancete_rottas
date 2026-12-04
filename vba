Sub Formatar()
    Dim ws As Worksheet, wbOrig As Workbook
    Dim cel As Range, rngVisivel As Range
    Dim ultimaLinha As Long
    Dim dic As Object

    Set wbOrig = ActiveWorkbook
    Set ws = ActiveSheet

    ' Carrega o plano antes de alterar qualquer coisa
    Set dic = CarregarNatureza()
    If dic Is Nothing Then Exit Sub

    Application.ScreenUpdating = False

    ' Remove imagem (ignora erro se não existir)
    On Error Resume Next
    ws.Pictures.Delete
    On Error GoTo 0

    With ws
        .AutoFilterMode = False
        .Rows("2:14").Delete Shift:=xlUp

        .Range("W1").Value = "Saldo"
        .Range("X1").Value = "Dif"
        .Range("Y1").Value = "Obs"
        .Range("W1:Y1").Font.Bold = True

        With .Cells.Font
            .Name = "Arial"
            .Size = 8
            .Strikethrough = False
            .Superscript = False
            .Subscript = False
            .OutlineFont = False
            .Shadow = False
            .Underline = xlUnderlineStyleNone
            .ColorIndex = 1
            .TintAndShade = 0
            .ThemeFont = xlThemeFontNone
        End With

        ultimaLinha = .Cells(.Rows.Count, "A").End(xlUp).Row

        .Range("A1:Y" & ultimaLinha).AutoFilter Field:=24, Operator:=xlFilterNoFill

        On Error Resume Next
        Set rngVisivel = .Range("X2:X" & ultimaLinha).SpecialCells(xlCellTypeVisible)
        On Error GoTo 0

        If Not rngVisivel Is Nothing Then
            For Each cel In rngVisivel
                cel.Formula = "=U" & cel.Row & "-W" & cel.Row
            Next cel
        End If

        .AutoFilterMode = False
        .Columns("X:X").AutoFit

        .Range("W2").Value = .Range("W1").Value
        .Range("X2").Value = .Range("X1").Value
        .Range("Y2").Value = .Range("Y1").Value
        .Range("W2:Y2").Font.Bold = True
        .Rows(1).Delete Shift:=xlUp

        ' Conferência da natureza (dados começam na linha 2)
        ultimaLinha = .Cells(.Rows.Count, "A").End(xlUp).Row
        If ultimaLinha >= 2 Then
            .Range("Y2:Y" & ultimaLinha).ClearContents
            ConferirNatureza ws, dic, ultimaLinha
        End If

        .Activate
    End With

    ActiveWindow.FreezePanes = False
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True

    ws.Range("A1").CurrentRegion.AutoFilter
    Application.ScreenUpdating = True
End Sub

Private Function CarregarNatureza() As Object
    Dim caminho As String, wbN As Workbook, wbAtual As Workbook
    Dim arr As Variant, i As Long, ult As Long
    Dim chave As String, nat As String
    Dim dic As Object

    caminho = Environ("USERPROFILE") & "\Icona\Cont" & ChrW(225) & "bil 2026 - Cont" & _
              ChrW(225) & "bil 2026\00 - Geral\Natureza das contas - Rottas.xlsx"

    If Dir(caminho) = "" Then
        MsgBox "Arquivo não encontrado:" & vbCrLf & caminho, vbCritical, "Natureza das contas"
        Exit Function
    End If

    Set wbAtual = ActiveWorkbook
    Set dic = CreateObject("Scripting.Dictionary")

    Application.ScreenUpdating = False
    Set wbN = Workbooks.Open(Filename:=caminho, UpdateLinks:=0, ReadOnly:=True)

    With wbN.Sheets(1)
        ult = .Cells(.Rows.Count, "A").End(xlUp).Row
        If ult >= 2 Then arr = .Range("A2:B" & ult).Value
    End With
    wbN.Close SaveChanges:=False
    wbAtual.Activate

    If IsArray(arr) Then
        For i = 1 To UBound(arr, 1)
            chave = Trim(CStr(arr(i, 1)))
            nat = UCase(Trim(CStr(arr(i, 2))))
            If chave <> "" Then
                If dic.Exists(chave) Then
                    If dic(chave) <> nat Then dic(chave) = "DUPLICADA"
                Else
                    dic.Add chave, nat
                End If
            End If
        Next i
    End If

    Set CarregarNatureza = dic
End Function

Private Sub ConferirNatureza(ws As Worksheet, dic As Object, ultimaLinha As Long)
    Dim r As Long, cod As String, nat As String, v As Variant

    For r = 2 To ultimaLinha - 1
        cod = Trim(CStr(ws.Cells(r, "A").Value))
        If cod <> "" Then
            If Not dic.Exists(cod) Then
                ws.Cells(r, "Y").Value = "Conta fora do plano"
            Else
                nat = dic(cod)
                If nat = "DUPLICADA" Then
                    ws.Cells(r, "Y").Value = "Natureza duplicada no plano"
                Else
                    v = ws.Cells(r, "U").Value
                    If Not IsEmpty(v) And Not IsError(v) Then
                        If nat = "DEVEDORA" And v < 0 Then
                            ws.Cells(r, "Y").Value = "Saldo credor em conta devedora"
                        ElseIf nat = "CREDORA" And v > 0 Then
                            ws.Cells(r, "Y").Value = "Saldo devedor em conta credora"
                        End If
                    End If
                End If
            End If
        End If
    Next r
End Sub

