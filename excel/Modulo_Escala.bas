Attribute VB_Name = "ModuloEscala"
Option Explicit

' ============================================================
'  AUTOMAÇÃO DA ESCALA — Supermercado (5x2 · 42h · 2 domingos)
'  Importe este módulo: ALT+F11 > Arquivo > Importar Arquivo
'  Depois execute CriarBotoes para adicionar os botões ao Dashboard
'  e salve a pasta como .xlsm (Habilitada para Macro)
' ============================================================

Private Function Config() As Worksheet
    Set Config = ThisWorkbook.Worksheets("Config")
End Function

Sub AtualizarAgora()
    Application.CalculateFull
    MsgBox "Escala recalculada para " & MonthName(Config().Range("B4").Value) & "/" & _
           Config().Range("B3").Value & ".", vbInformation, "Escala"
End Sub

Sub NovoMes()
    With Config()
        If .Range("B4").Value >= 12 Then
            .Range("B4").Value = 1
            .Range("B3").Value = .Range("B3").Value + 1
        Else
            .Range("B4").Value = .Range("B4").Value + 1
        End If
    End With
    Application.CalculateFull
    MsgBox "Escala criada para " & MonthName(Config().Range("B4").Value) & "/" & _
           Config().Range("B3").Value & ".", vbInformation, "NOVO MÊS"
End Sub

Sub ReorganizarFolgas()
    Config().Range("B5").Value = Config().Range("B5").Value + 1
    Application.CalculateFull
    MsgBox "Folgas redistribuídas com nova semente (" & Config().Range("B5").Value & _
           "). As regras 5x2, 42h e 2 domingos de folga continuam garantidas.", _
           vbInformation, "REORGANIZAR FOLGAS"
End Sub

Sub MarcarAusencia()
    Dim nome As String, tipo As String, ini As String, fim As String
    Dim pos As Variant
    nome = InputBox("Nome do funcionário (igual à aba Config):", "Férias / Afastamento")
    If nome = "" Then Exit Sub
    pos = Application.Match(nome, Config().Range("B15:B50"), 0)
    If IsError(pos) Then
        MsgBox "Funcionário não encontrado na aba Config.", vbExclamation
        Exit Sub
    End If
    tipo = InputBox("Digite F para FÉRIAS ou A para AFASTAMENTO:", "Tipo")
    ini = InputBox("Início (dd/mm/aaaa):", "Início")
    fim = InputBox("Fim (dd/mm/aaaa):", "Fim")
    If UCase(tipo) = "F" Then
        Config().Cells(14 + pos, "E").Value = CDate(ini)
        Config().Cells(14 + pos, "F").Value = CDate(fim)
    Else
        Config().Cells(14 + pos, "G").Value = CDate(ini)
        Config().Cells(14 + pos, "H").Value = CDate(fim)
    End If
    Application.CalculateFull
    MsgBox "Registro aplicado e escala recalculada.", vbInformation
End Sub

Sub CopiarParaHistorico()
    Dim wsB As Worksheet, wsH As Worksheet
    Dim r As Long, ultimaB As Long, ultimaH As Long
    Dim chave As String
    Set wsB = ThisWorkbook.Worksheets("BaseDados")
    Set wsH = ThisWorkbook.Worksheets("Historico")
    chave = Format(DateSerial(Config().Range("B3").Value, Config().Range("B4").Value, 1), "yyyy-mm")

    Application.ScreenUpdating = False
    ' remove arquivamento anterior do mesmo mês
    For r = wsH.Cells(wsH.Rows.Count, 1).End(xlUp).Row To 4 Step -1
        If wsH.Cells(r, 1).Value = chave Then wsH.Rows(r).Delete
    Next r
    ultimaB = wsB.Cells(wsB.Rows.Count, "D").End(xlUp).Row
    ultimaH = wsH.Cells(wsH.Rows.Count, 2).End(xlUp).Row + 1
    If ultimaH < 4 Then ultimaH = 4
    For r = 2 To ultimaB
        If wsB.Cells(r, "D").Value <> "" Then
            wsH.Cells(ultimaH, 1).Value = chave
            wsH.Range(wsH.Cells(ultimaH, 2), wsH.Cells(ultimaH, 14)).Value = _
                wsB.Range(wsB.Cells(r, "A"), wsB.Cells(r, "M")).Value
            ultimaH = ultimaH + 1
        End If
    Next r
    Application.ScreenUpdating = True
    MsgBox "Mês " & chave & " arquivado no Histórico (" & (ultimaH - 4) & " linhas).", _
           vbInformation, "HISTÓRICO"
End Sub

Sub ExportarCSV()
    Dim wsB As Worksheet, wbN As Workbook
    Dim ultimaB As Long, caminho As String, chave As String
    Set wsB = ThisWorkbook.Worksheets("BaseDados")
    chave = Format(DateSerial(Config().Range("B3").Value, Config().Range("B4").Value, 1), "yyyy-mm")
    caminho = ThisWorkbook.Path & Application.PathSeparator & "escala_" & chave & ".csv"

    Application.ScreenUpdating = False
    Set wbN = Workbooks.Add(xlWBATWorksheet)
    wsB.Range("A1:M1").Copy wbN.Sheets(1).Range("A1")
    ultimaB = wsB.Cells(wsB.Rows.Count, "D").End(xlUp).Row
    wsB.Range("A2:M" & ultimaB).Copy
    wbN.Sheets(1).Range("A2").PasteSpecial xlPasteValues
    Application.CutCopyMode = False
    Application.DisplayAlerts = False
    On Error Resume Next
    wbN.SaveAs Filename:=caminho, FileFormat:=62, Local:=True ' 62 = xlCSVUTF8
    If Err.Number <> 0 Then
        wbN.SaveAs Filename:=caminho, FileFormat:=xlCSV, Local:=True
        Err.Clear
    End If
    On Error GoTo 0
    wbN.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Escala exportada para Power BI:" & vbCrLf & caminho, vbInformation, "EXPORTAR CSV"
End Sub

Sub CriarBotoes()
    Dim ws As Worksheet
    Dim rotulos As Variant, macros As Variant, larguras As Variant
    Dim i As Long, esq As Single
    Dim shp As Shape
    Set ws = ThisWorkbook.Worksheets("Dashboard")

    For Each shp In ws.Shapes
        If shp.Type = msoFormControl Then shp.Delete
    Next shp

    rotulos = Array("ATUALIZAR ESCALA", "NOVO MÊS", "REORGANIZAR FOLGAS", _
                    "FÉRIAS / AFASTAMENTO", "COPIAR HISTÓRICO", "EXPORTAR CSV (POWER BI)")
    macros = Array("AtualizarAgora", "NovoMes", "ReorganizarFolgas", _
                   "MarcarAusencia", "CopiarParaHistorico", "ExportarCSV")
    larguras = Array(140, 100, 160, 160, 140, 200)

    esq = 10
    For i = LBound(rotulos) To UBound(rotulos)
        With ws.Buttons.Add(esq, 6, larguras(i), 28)
            .Caption = rotulos(i)
            .OnAction = macros(i)
            .Font.Size = 10
            .Font.Bold = True
        End With
        esq = esq + larguras(i) + 8
    Next i
    MsgBox "Botões criados no Dashboard! Salve a pasta como .xlsm para mantê-los.", _
           vbInformation, "Botões"
End Sub
