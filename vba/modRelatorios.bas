Attribute VB_Name = "modRelatorios"
Option Explicit

' Rotinas do menu: Mailing, Massivas, TentLig e Limpar Relatórios.
' Cada uma trata a aba de mesmo nome, onde o relatório exportado foi colado.

Private Const HORARIO_INICIAL As String = "08:00:00"
Private Const TAMANHO_MINIMO_CHAVE As Long = 24

' ============================================================ MAILING
' Remove o cabeçalho deslocado e descarta registros incompletos:
' coluna C (contrato) vazia ou chave da coluna B com menos de 24 caracteres.
Sub RelatorioMailing()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    Dim valorB As String

    Set ws = ThisWorkbook.Sheets("Mailing")

    ' Verifica se a planilha está completamente vazia
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
        MsgBox "A planilha 'Mailing' está vazia. Nenhuma ação foi realizada.", vbExclamation
        Exit Sub
    End If

    ' Se A1 estiver vazio (ou só espaços), exclui a primeira linha
    If Trim(ws.Range("A1").Value) = "" Then
        ws.Rows(1).Delete
    End If

    ' Atualiza a última linha após possível exclusão
    lastRow = ws.Cells(ws.Rows.Count, "C").End(xlUp).Row

    ' Percorre de baixo para cima, preservando a nova primeira linha (cabeçalho)
    For i = lastRow To 2 Step -1

        valorB = Trim(ws.Cells(i, "B").Value)
        valorB = Replace(valorB, " ", "") ' remove espaços

        ' Exclui se coluna C estiver vazia
        If Trim(ws.Cells(i, "C").Value) = "" Then
            ws.Rows(i).Delete
        ' Exclui se a chave da coluna B for curta demais
        ElseIf Len(valorB) < TAMANHO_MINIMO_CHAVE Then
            ws.Rows(i).Delete
        End If

    Next i

    MsgBox "Mailing Finalizado!"

End Sub

' ============================================================ MASSIVAS
' Data da ação (coluna G) em yyyymmdd e hora da ação (coluna H) sequencial,
' a partir das 08:00:00, um segundo por linha.
Sub RelatorioMassivas()

    Dim ws As Worksheet
    Dim i As Long
    Dim UltimaLinha As Long
    Dim horario As Date

    Set ws = ThisWorkbook.Sheets("Massivas")

    ' Verifica se a planilha está completamente vazia
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
        MsgBox "A planilha 'Massivas' está vazia. Nenhuma ação foi realizada.", vbExclamation
        Exit Sub
    End If

    ' Verifica se A1 está vazia (ou só com espaços) e exclui a primeira linha
    If Trim(ws.Range("A1").Value) = "" Then
        ws.Rows(1).Delete
    End If

    ' Atualiza UltimaLinha depois da possível exclusão
    UltimaLinha = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    '--- Converter datas na Coluna G para formato yyyymmdd e mudar para Geral
    For i = 2 To UltimaLinha 'considerando cabeçalho na linha 1
        If IsDate(ws.Cells(i, "G").Value) Then
            ws.Cells(i, "G").Value = Format(ws.Cells(i, "G").Value, "yyyymmdd")
            ws.Cells(i, "G").NumberFormat = "General"
        End If
    Next i

    '--- Preencher coluna H (HORAACAO) com horários a partir de 08:00:00 aumentando 1 segundo por linha
    horario = TimeValue(HORARIO_INICIAL)

    For i = 2 To UltimaLinha
        ws.Cells(i, "H").Value = horario
        ws.Cells(i, "H").NumberFormat = "hh:mm:ss"
        horario = DateAdd("s", 1, horario) ' adiciona 1 segundo
    Next i

    MsgBox "Massivas Finalizado!"

End Sub

' ============================================================ TENTLIG
' Trata as tentativas de ligação do discador e dos operadores, junta as duas
' numa base única na aba TentLig, com hora sequencial e sem duplicados.
Sub RelatorioTentLigOp()

    Dim wsOperadores As Worksheet
    Dim wsDiscador As Worksheet
    Dim wsFinal As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim lastRowDestino As Long
    Dim horario As Date
    Dim i As Long

    Set wsOperadores = ThisWorkbook.Sheets("TentLig Operadores")
    Set wsDiscador = ThisWorkbook.Sheets("TentLig Discador")
    Set wsFinal = ThisWorkbook.Sheets("TentLig")

    '====================
    ' ETAPA 1 - TRATAMENTO TENTLIG DISCADOR
    '====================
    If Application.WorksheetFunction.CountA(wsDiscador.Cells) = 0 Then
        MsgBox "A planilha 'TentLig Discador' está vazia. Nenhuma ação foi realizada.", vbExclamation
        Exit Sub
    End If

    If Trim(wsDiscador.Range("A1").Value) = "" Then
        wsDiscador.Rows(1).Delete
    End If

    lastRow = wsDiscador.Cells(wsDiscador.Rows.Count, "C").End(xlUp).Row

    horario = TimeValue(HORARIO_INICIAL)
    For i = 2 To lastRow
        wsDiscador.Cells(i, "F").Value = horario
        horario = DateAdd("s", 1, horario)
    Next i

    '====================
    ' ETAPA 2 - TRATAMENTO TENTLIG OPERADORES
    '====================
    If Application.WorksheetFunction.CountA(wsOperadores.Cells) = 0 Then
        MsgBox "A planilha 'TentLig Operadores' está vazia. Nenhuma ação foi realizada.", vbExclamation
        Exit Sub
    End If

    If Trim(wsOperadores.Range("A1").Value) = "" Then
        wsOperadores.Rows(1).Delete
    End If

    lastRow = wsOperadores.Cells(wsOperadores.Rows.Count, "C").End(xlUp).Row
    lastCol = wsOperadores.Cells(1, wsOperadores.Columns.Count).End(xlToLeft).Column

    horario = TimeValue(HORARIO_INICIAL)
    For i = 2 To lastRow
        wsOperadores.Cells(i, "F").Value = horario
        horario = DateAdd("s", 1, horario)
    Next i

    '--- Remover linhas com S ou T vazias ---
    For i = lastRow To 2 Step -1
        If Trim(wsOperadores.Cells(i, "S").Value) = "" Or _
            Trim(wsOperadores.Cells(i, "T").Value) = "" Then
            wsOperadores.Rows(i).Delete
        End If
    Next i

    ' Atualiza última linha novamente
    lastRow = wsOperadores.Cells(wsOperadores.Rows.Count, "A").End(xlUp).Row

    '====================
    ' ETAPA 3 - COPIAR OPERADORES -> DISCADOR
    '====================
    ' Se a limpeza acima removeu todas as linhas, não há o que copiar (sem
    ' essa checagem, o intervalo A2:<lastCol>1 levaria o cabeçalho junto).
    If lastRow >= 2 Then
        wsOperadores.Range("A2", wsOperadores.Cells(lastRow, lastCol)).Copy
        lastRowDestino = wsDiscador.Cells(wsDiscador.Rows.Count, "A").End(xlUp).Row + 1
        wsDiscador.Range("A" & lastRowDestino).PasteSpecial xlPasteValues
        Application.CutCopyMode = False
    End If

    '====================
    ' ETAPA 4 - COPIAR DISCADOR -> TENTLIG FINAL
    '====================
    lastRow = wsDiscador.Cells(wsDiscador.Rows.Count, "A").End(xlUp).Row
    lastCol = wsDiscador.Cells(1, wsDiscador.Columns.Count).End(xlToLeft).Column

    wsDiscador.Range("A1", wsDiscador.Cells(lastRow, lastCol)).Copy
    wsFinal.Range("A1").PasteSpecial xlPasteValues
    Application.CutCopyMode = False

    '====================
    ' ETAPA 5 - LIMPAR PLANILHAS INTERMEDIÁRIAS
    '====================
    With wsDiscador
        .Cells.ClearContents
        Application.Goto .Range("A1"), True
    End With

    wsOperadores.UsedRange.ClearContents

    '====================
    ' ETAPA 6 - CONVERTER COLUNA F PARA HORA E REMOVER DUPLICIDADES
    '====================
    With wsFinal
        lastRow = .Cells(.Rows.Count, "A").End(xlUp).Row

        If lastRow > 1 Then
            .Range("F2:F" & lastRow).NumberFormat = "hh:mm:ss"
            For i = 2 To lastRow
                If Not IsEmpty(.Cells(i, "F")) Then
                    On Error Resume Next
                    .Cells(i, "F").Value = TimeValue(.Cells(i, "F").Value)
                    On Error GoTo 0
                End If
            Next i

            ' Remove duplicados pela coluna A
            .Range("A1").CurrentRegion.RemoveDuplicates Columns:=1, Header:=xlYes
        End If
    End With

    MsgBox "Processo concluído! TentLig Finalizado.", vbInformation
    ' Voltar para a planilha Menu
    ThisWorkbook.Sheets("Menu").Activate
End Sub

' ============================================================ LIMPAR
' Zera as abas de trabalho para o relatório do dia seguinte.
Sub LimparConteudoPlanilhas()

    Dim nomesPlanilhas As Variant
    Dim nome As Variant
    Dim ws As Worksheet
    Dim resposta As VbMsgBoxResult

    ' Lista com os nomes das planilhas
    nomesPlanilhas = Array("Massivas", "Mailing", "TentLig", "Operadores", "TentLig Discador", "TentLig Operadores")

    ' Mensagem de confirmação
    resposta = MsgBox("Tem certeza que deseja excluir TODO o conteúdo das planilhas: " & _
                      Join(nomesPlanilhas, ", ") & "?", _
                      vbYesNo + vbExclamation, "Confirmação")

    If resposta <> vbYes Then
        MsgBox "Ação cancelada.", vbInformation
        Exit Sub
    End If

    ' Loop para limpar o conteúdo
    For Each nome In nomesPlanilhas
        On Error Resume Next
        Set ws = ThisWorkbook.Sheets(nome)
        On Error GoTo 0

        If Not ws Is Nothing Then
            ws.Cells.Clear ' Limpa tudo: conteúdo e formatação
        Else
            MsgBox "Planilha '" & nome & "' não encontrada.", vbExclamation
        End If

        Set ws = Nothing
    Next nome

    MsgBox "Limpeza dos relatórios concluída!", vbInformation

End Sub
