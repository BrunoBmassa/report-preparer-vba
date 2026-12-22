Attribute VB_Name = "modOperadores"
Option Explicit

' Relatório de operadores: resolve os IDs de operador e supervisor pela aba
' "Lista Operadores", sinaliza quem falta cadastrar, converte os tempos para
' hh:mm:ss e padroniza a jornada.
'
' Layout esperado na aba "Operadores" (relatório exportado):
'   A data | B ID operador | C ID supervisor | D e E horas em hhmmss
'   G a T  14 tempos em segundos | U nome do operador | coluna "Jornada"

Private Const PREFIXO_ID_OPERADOR As String = "t"   ' ID válido começa com esta letra
Private Const JORNADA_PADRAO As Double = 8.8
Private Const ABA_CONFIG As String = "Configuração"   ' coluna A: operadores a tirar do relatório

Sub RelatoriodeOperadores()

    Dim ws As Worksheet, wsLista As Worksheet
    Dim UltimaLinha As Long, lastRow As Long
    Dim colOrigIni As Long, colOrigFim As Long, colNovaIni As Long
    Dim i As Long
    Dim formulaStr As String
    Dim rng As Range, cell As Range
    Dim v As String

    Dim dictOperadores As Object
    Dim remover As Object
    Dim ultimaLista As Long
    Dim nome As String, nomeOriginal As String
    Dim idOp As String, idSup As String
    Dim linhaNova As Long
    Dim colJornada As Long

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Set ws = ThisWorkbook.Sheets("Operadores")
    Set wsLista = ThisWorkbook.Sheets("Lista Operadores")

    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
        MsgBox "A planilha 'Operadores' está vazia.", vbExclamation
        GoTo CleanUp
    End If

    UltimaLinha = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    If UltimaLinha < 2 Then GoTo CleanUp

    ' =========================
    ' FORMATAR DATA
    ' =========================
    For i = 2 To UltimaLinha
        If IsDate(ws.Cells(i, "A").Value) Then
            ws.Cells(i, "A").Value = Format(ws.Cells(i, "A").Value, "yyyymmdd")
            ws.Cells(i, "A").NumberFormat = "General"
        End If
    Next i

    ' =========================
    ' DICIONÁRIO OPERADORES
    ' =========================
    Set dictOperadores = CreateObject("Scripting.Dictionary")

    ultimaLista = wsLista.Cells(wsLista.Rows.Count, "A").End(xlUp).Row

    For i = 2 To ultimaLista
        If Trim(wsLista.Cells(i, 1).Value) <> "" Then
            dictOperadores(NormalizarTexto(wsLista.Cells(i, 1).Value)) = _
                Array(Trim(wsLista.Cells(i, 2).Value), Trim(wsLista.Cells(i, 3).Value))
        End If
    Next i

    Dim colNomeOperador As Long: colNomeOperador = 21
    Dim colIdOperador As Long: colIdOperador = 2
    Dim colIdSupervisor As Long: colIdSupervisor = 3

    UltimaLinha = ws.Cells(ws.Rows.Count, colNomeOperador).End(xlUp).Row

    ' =========================
    ' AJUSTE DE IDS
    ' =========================
    For i = 2 To UltimaLinha

        nomeOriginal = Trim(ws.Cells(i, colNomeOperador).Value)
        nome = NormalizarTexto(nomeOriginal)

        idOp = Replace(Trim(ws.Cells(i, colIdOperador).Value), "-", "")

        If idOp = "" Or LCase(Left(idOp, 1)) <> PREFIXO_ID_OPERADOR Then

            If dictOperadores.exists(nome) Then

                If dictOperadores(nome)(0) <> "" Then
                    ws.Cells(i, colIdOperador).Value = dictOperadores(nome)(0)

                    If dictOperadores(nome)(1) <> "" Then
                        ws.Cells(i, colIdSupervisor).Value = dictOperadores(nome)(1)
                    End If
                End If

            Else
                ' Não cadastrado: entra no fim da lista, em vermelho, para alguém completar
                If Application.WorksheetFunction.CountIf(wsLista.Columns(1), nomeOriginal) = 0 Then
                    linhaNova = wsLista.Cells(wsLista.Rows.Count, "A").End(xlUp).Row + 1
                    wsLista.Cells(linhaNova, 1).Value = nomeOriginal
                    wsLista.Cells(linhaNova, 1).Interior.Color = RGB(255, 0, 0)
                End If

                dictOperadores(nome) = Array("", "")
            End If

        End If

    Next i

    ' =========================
    ' REMOÇÕES
    ' =========================
    UltimaLinha = ws.Cells(ws.Rows.Count, colNomeOperador).End(xlUp).Row

    For i = UltimaLinha To 2 Step -1

        idOp = Replace(Trim(ws.Cells(i, colIdOperador).Value), "-", "")

        If idOp = "" Or LCase(Left(idOp, 1)) <> PREFIXO_ID_OPERADOR Then
            If InStr(ws.Cells(i, colIdOperador).Value, "-") > 0 Then
                ws.Rows(i).Delete
            End If
        End If

    Next i

    ' Operadores que não devem constar no relatório (lista na aba de configuração)
    Set remover = OperadoresARemover()
    If remover.Count > 0 Then
        UltimaLinha = ws.Cells(ws.Rows.Count, colNomeOperador).End(xlUp).Row
        For i = UltimaLinha To 2 Step -1
            If remover.exists(NormalizarTexto(ws.Cells(i, colNomeOperador).Value)) Then
                ws.Rows(i).Delete
            End If
        Next i
    End If

    ' =========================
    ' CONVERSÃO TEMPO (PADRÃO ORIGINAL G:T)
    ' =========================
    colOrigIni = 7
    colOrigFim = 20

    lastRow = ws.Cells(ws.Rows.Count, colOrigIni).End(xlUp).Row
    If lastRow >= 2 Then

        colNovaIni = colOrigFim + 1

        ws.Columns(colNovaIni).Resize(, 14).Insert Shift:=xlToRight

        For i = 0 To 13

            ws.Cells(1, colNovaIni + i).Value = ws.Cells(1, colOrigIni + i).Value

            formulaStr = "=TEXTO(" & ws.Cells(2, colOrigIni + i).Address(False, False) & "/86400;""hh:mm:ss"")"

            ws.Range(ws.Cells(2, colNovaIni + i), ws.Cells(lastRow, colNovaIni + i)).FormulaLocal = formulaStr

        Next i

        ' Transformar em valores
        With ws.Range(ws.Cells(2, colNovaIni), ws.Cells(lastRow, colNovaIni + 13))
            .Value = .Value
        End With

        ' Substituir erros por "-"
        Set rng = ws.Range(ws.Cells(2, colNovaIni), ws.Cells(lastRow, colNovaIni + 13))
        For Each cell In rng
            If IsError(cell.Value) Then cell.Value = "-"
        Next cell

        ' Excluir originais
        ws.Columns(colOrigIni).Resize(, 14).Delete

    End If

    ' =========================
    ' FORMATAR COLUNAS D E
    ' =========================
    UltimaLinha = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    For i = 2 To UltimaLinha

        ' COLUNA D
        v = Trim(ws.Cells(i, "D").Value)

        If IsNumeric(v) Then
            v = Format(v, "000000")
            ws.Cells(i, "D").Value = TimeSerial(Left(v, 2), Mid(v, 3, 2), Right(v, 2))
            ws.Cells(i, "D").NumberFormat = "hh:mm:ss"
        End If

        ' COLUNA E
        v = Trim(ws.Cells(i, "E").Value)

        If IsNumeric(v) Then
            v = Format(v, "000000")
            ws.Cells(i, "E").Value = TimeSerial(Left(v, 2), Mid(v, 3, 2), Right(v, 2))
            ws.Cells(i, "E").NumberFormat = "hh:mm:ss"
        End If

    Next i

    ' =========================
    ' REMOÇÃO FINAL
    ' =========================
    For i = UltimaLinha To 2 Step -1

        idOp = Replace(Trim(ws.Cells(i, colIdOperador).Value), "-", "")
        idSup = Replace(Trim(ws.Cells(i, colIdSupervisor).Value), "-", "")

        If idOp = "" Or idSup = "" Then
            ws.Rows(i).Delete
        End If

    Next i

    ' =========================
    ' JORNADA PADRÃO
    ' =========================
    colJornada = 0

    For i = 1 To ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        If Trim(LCase(ws.Cells(1, i).Value)) = "jornada" Then
            colJornada = i
            Exit For
        End If
    Next i

    ' Recalcula última linha depois das exclusões
    UltimaLinha = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    If colJornada > 0 Then
        For i = 2 To UltimaLinha
            ws.Cells(i, colJornada).Value = JORNADA_PADRAO
        Next i
        ws.Columns(colJornada).NumberFormat = "0.0"
    End If

    MsgBox "Operadores Finalizado!", vbInformation

CleanUp:
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Erro: " & Err.Number & " - " & Err.Description, vbCritical
    Resume CleanUp

End Sub

' Nomes (normalizados) listados na coluna A da aba de configuração, a partir
' da linha 2. Sem a aba, ninguém é removido.
Private Function OperadoresARemover() As Object

    Dim dict As Object
    Dim wsCfg As Worksheet
    Dim i As Long, ultima As Long

    Set dict = CreateObject("Scripting.Dictionary")

    On Error Resume Next
    Set wsCfg = ThisWorkbook.Sheets(ABA_CONFIG)
    On Error GoTo 0

    If Not wsCfg Is Nothing Then
        ultima = wsCfg.Cells(wsCfg.Rows.Count, "A").End(xlUp).Row
        For i = 2 To ultima
            If Trim(wsCfg.Cells(i, 1).Value) <> "" Then
                dict(NormalizarTexto(wsCfg.Cells(i, 1).Value)) = True
            End If
        Next i
    End If

    Set OperadoresARemover = dict

End Function

' Minúsculas, sem acento e sem espaço duplicado: é a chave do cruzamento
' com a lista mestre, para "José  da Silva" e "jose da silva" baterem.
Function NormalizarTexto(ByVal txt As String) As String

    Dim s As String
    s = LCase(Trim(txt))

    s = Replace(s, "á", "a")
    s = Replace(s, "à", "a")
    s = Replace(s, "ã", "a")
    s = Replace(s, "â", "a")

    s = Replace(s, "é", "e")
    s = Replace(s, "è", "e")
    s = Replace(s, "ê", "e")

    s = Replace(s, "í", "i")

    s = Replace(s, "ó", "o")
    s = Replace(s, "ô", "o")
    s = Replace(s, "õ", "o")

    s = Replace(s, "ú", "u")

    s = Replace(s, "ç", "c")

    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop

    NormalizarTexto = s

End Function
