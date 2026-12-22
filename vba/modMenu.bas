Attribute VB_Name = "modMenu"
Option Explicit

' Monta a aba Menu: um botão para cada rotina, o atalho de limpeza e o link
' para a aba "Como usar". Rodar uma vez depois de importar os módulos.

Private Const AZUL As Long = &H794E1F         ' RGB(31, 78, 121), em BGR
Private Const AZUL_CLARO As Long = &HE6C39C   ' RGB(156, 195, 230), em BGR

Sub CriarMenu()

    Dim ws As Worksheet
    Dim shp As Shape
    Dim botoes As Variant
    Dim i As Long
    Dim topo As Double

    Set ws = ThisWorkbook.Sheets("Menu")

    ' Apaga botões de uma execução anterior
    For i = ws.Shapes.Count To 1 Step -1
        If Left(ws.Shapes(i).Name, 4) = "btn_" Then ws.Shapes(i).Delete
    Next i

    ws.Cells.Interior.Color = RGB(232, 232, 232)
    ws.Range("A1:F18").Interior.Color = RGB(255, 255, 255)
    ws.Range("A1:F3").Interior.Color = AZUL
    With ws.Range("A2")
        .Value = "Preparador de Relatórios"
        .Font.Bold = True
        .Font.Size = 14
        .Font.Color = RGB(255, 255, 255)
    End With

    ' rótulo | macro | espaço extra antes do botão
    botoes = Array( _
        Array("Preparar Mailing", "RelatorioMailing", 0), _
        Array("Preparar Massivas", "RelatorioMassivas", 0), _
        Array("Preparar Tentlig", "RelatorioTentLigOp", 18), _
        Array("Preparar Operadores", "RelatoriodeOperadores", 0))

    topo = ws.Range("A5").Top
    For i = LBound(botoes) To UBound(botoes)
        topo = topo + botoes(i)(2)
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("B1").Left, topo, 190, 28)
        With shp
            .Name = "btn_" & botoes(i)(1)
            .OnAction = botoes(i)(1)
            .Fill.ForeColor.RGB = AZUL
            .Line.ForeColor.RGB = AZUL_CLARO
            With .TextFrame2.TextRange
                .Text = botoes(i)(0)
                .Font.Bold = msoTrue
                .Font.Size = 11
                .Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
                .ParagraphFormat.Alignment = msoAlignCenter
            End With
            .TextFrame2.VerticalAnchor = msoAnchorMiddle
        End With
        topo = topo + 36
    Next i

    ' Limpar relatórios (texto clicável) e Ajuda (link para a aba Como usar)
    Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, ws.Range("C1").Left, topo + 6, 120, 20)
    With shp
        .Name = "btn_LimparConteudoPlanilhas"
        .OnAction = "LimparConteudoPlanilhas"
        .Line.Visible = msoFalse
        .Fill.Visible = msoFalse
        .TextFrame2.TextRange.Text = "Limpar Relatórios"
        .TextFrame2.TextRange.Font.Size = 10
    End With

    On Error Resume Next
    ws.Hyperlinks.Add Anchor:=ws.Range("F17"), Address:="", _
        SubAddress:="'Como usar'!A1", TextToDisplay:="Ajuda"
    On Error GoTo 0

    ws.Activate
    ws.Range("A1").Select
    MsgBox "Menu criado.", vbInformation

End Sub
