Attribute VB_Name = "Módulo1"
Option Explicit

' ============================================================
' CONFIGURAÇÕES GERAIS
' ============================================================
Private Const NOME_ABA_CONFIG As String = "config_emails"
Private Const NOME_TABELA_CONFIG As String = "tb_emails"

' ============================================================
' FUNÇÃO ORIGINAL — MANTIDA
' ============================================================
Function HorarioRelatorio() As String
    Dim horariosValidos(4) As Integer
    horariosValidos(0) = 10
    horariosValidos(1) = 12
    horariosValidos(2) = 14
    horariosValidos(3) = 16
    horariosValidos(4) = 18
    
    Dim horaAtual As Integer
    horaAtual = Hour(Now)
    
    Dim ultimoHorario As Integer
    ultimoHorario = horariosValidos(0)
    
    Dim i As Integer
    For i = 0 To 4
        If horaAtual >= horariosValidos(i) Then
            ultimoHorario = horariosValidos(i)
        End If
    Next i
    
    HorarioRelatorio = Format(ultimoHorario, "00") & ":00"
End Function

' ============================================================
' MACRO PRINCIPAL
' Lê a tabela tb_emails e abre os e-mails para revisão
' ============================================================
Sub EnviarTodosRelatorios()

    Dim wsConfig As Worksheet
    Dim tbl As ListObject
    Dim linha As ListRow
    
    Dim colAtivo As Long
    Dim colAba As Long
    Dim colRange As Long
    Dim colDestinatarios As Long
    Dim colCC As Long
    Dim colAssunto As Long
    
    Dim nomeAba As String
    Dim enderecoRange As String
    Dim destinatarios As String
    Dim cc As String
    Dim assunto As String
    Dim ativo As String
    
    Dim wsRelatorio As Worksheet
    Dim rngRelatorio As Range
    
    Dim outApp As Object
    Dim caminhoImg As String
    
    Dim totalPreparados As Long
    Dim totalIgnorados As Long
    Dim totalErros As Long
    Dim totalLimpados As Long
    Dim logExecucao As String
    
    On Error GoTo ErroGeral
    
    ' IMPORTANTE:
    ' ScreenUpdating precisa ficar TRUE porque CopyPicture depende da renderização visual do Excel.
    Application.ScreenUpdating = True
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    
    ' Verifica aba de configuração
    If Not WorksheetExiste(NOME_ABA_CONFIG) Then
        MsgBox "A aba '" & NOME_ABA_CONFIG & "' não foi encontrada.", vbCritical
        GoTo Finalizar
    End If
    
    Set wsConfig = ThisWorkbook.Worksheets(NOME_ABA_CONFIG)
    
    ' Verifica tabela de configuração
    On Error Resume Next
    Set tbl = wsConfig.ListObjects(NOME_TABELA_CONFIG)
    On Error GoTo ErroGeral
    
    If tbl Is Nothing Then
        MsgBox "A tabela '" & NOME_TABELA_CONFIG & "' não foi encontrada na aba '" & NOME_ABA_CONFIG & "'.", vbCritical
        GoTo Finalizar
    End If
    
    If tbl.DataBodyRange Is Nothing Then
        MsgBox "A tabela '" & NOME_TABELA_CONFIG & "' não possui linhas de configuração.", vbExclamation
        GoTo Finalizar
    End If
    
    ' Índices das colunas
    colAtivo = ObterIndiceColuna(tbl, "Ativo")
    colAba = ObterIndiceColuna(tbl, "Aba")
    colRange = ObterIndiceColuna(tbl, "Range")
    colDestinatarios = ObterIndiceColuna(tbl, "Destinatarios")
    colCC = ObterIndiceColuna(tbl, "CC")
    colAssunto = ObterIndiceColuna(tbl, "Assunto")
    
    If colAtivo = 0 Or colAba = 0 Or colRange = 0 Or _
       colDestinatarios = 0 Or colCC = 0 Or colAssunto = 0 Then
       
        MsgBox "A tabela '" & NOME_TABELA_CONFIG & "' precisa conter exatamente estas colunas:" & vbCrLf & _
               "Ativo, Aba, Range, Destinatarios, CC, Assunto", vbCritical
        GoTo Finalizar
    End If
    
    ' Abre Outlook
    Set outApp = CreateObject("Outlook.Application")
    
    logExecucao = "Resumo da preparação dos e-mails:" & vbCrLf & vbCrLf
    
    ' Percorre linhas da tabela
    For Each linha In tbl.ListRows
    
        On Error GoTo ErroLinha
        
        ativo = Trim(CStr(linha.Range.Cells(1, colAtivo).Value))
        nomeAba = Trim(CStr(linha.Range.Cells(1, colAba).Value))
        enderecoRange = Trim(CStr(linha.Range.Cells(1, colRange).Value))
        destinatarios = Trim(CStr(linha.Range.Cells(1, colDestinatarios).Value))
        cc = Trim(CStr(linha.Range.Cells(1, colCC).Value))
        assunto = Trim(CStr(linha.Range.Cells(1, colAssunto).Value))
        
        ' Ignora linhas não ativas
        If Not EhLinhaAtiva(ativo) Then
            totalIgnorados = totalIgnorados + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": ignorada. Ativo = '" & ativo & "'." & vbCrLf
            GoTo ProximaLinha
        End If
        
        ' Validações obrigatórias
        If nomeAba = "" Then
            totalErros = totalErros + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": erro. Campo Aba vazio." & vbCrLf
            GoTo ProximaLinha
        End If
        
        If enderecoRange = "" Then
            totalErros = totalErros + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": erro. Campo Range vazio." & vbCrLf
            GoTo ProximaLinha
        End If
        
        If destinatarios = "" Then
            totalErros = totalErros + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": erro. Campo Destinatarios vazio." & vbCrLf
            GoTo ProximaLinha
        End If
        
        If assunto = "" Then
            totalErros = totalErros + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": erro. Campo Assunto vazio." & vbCrLf
            GoTo ProximaLinha
        End If
        
        ' Verifica se a aba existe
        If Not WorksheetExiste(nomeAba) Then
            totalErros = totalErros + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": erro. Aba '" & nomeAba & "' não encontrada." & vbCrLf
            GoTo ProximaLinha
        End If
        
        Set wsRelatorio = ThisWorkbook.Worksheets(nomeAba)
        
        ' Verifica se o range existe
        Set rngRelatorio = Nothing
        
        On Error Resume Next
        Set rngRelatorio = wsRelatorio.Range(enderecoRange)
        On Error GoTo ErroLinha
        
        If rngRelatorio Is Nothing Then
            totalErros = totalErros + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": erro. Range '" & enderecoRange & "' inválido na aba '" & nomeAba & "'." & vbCrLf
            GoTo ProximaLinha
        End If
        
        ' Caminho temporário em BMP
        caminhoImg = Environ$("TEMP") & "\relatorio_" & _
                     LimparNomeArquivo(nomeAba) & "_" & _
                     Format(Now, "yyyymmdd_hhnnss") & "_" & _
                     linha.Index & ".bmp"
        
        ' Exporta range como imagem BMP
        If Not ExportarRangeComoImagem(rngRelatorio, caminhoImg) Then
            totalErros = totalErros + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": erro ao exportar imagem. Aba: '" & nomeAba & "', Range: '" & enderecoRange & "'." & vbCrLf
            GoTo ProximaLinha
        End If
        
        ' Cria e exibe e-mail com imagem inserida diretamente no corpo
        If EnviarEmailComImagemNoCorpo(outApp, destinatarios, cc, assunto, caminhoImg) Then
            totalPreparados = totalPreparados + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": e-mail aberto para revisão. Aba: '" & nomeAba & "', Range: '" & enderecoRange & "'." & vbCrLf
        Else
            totalErros = totalErros + 1
            logExecucao = logExecucao & "- Linha " & linha.Index & ": erro ao criar e-mail no Outlook." & vbCrLf
        End If
        
        ' Apaga a imagem temporária após ela ter sido embutida no e-mail
        On Error Resume Next
        If caminhoImg <> "" Then
            If Dir(caminhoImg) <> "" Then
                Kill caminhoImg
                If Err.Number = 0 Then totalLimpados = totalLimpados + 1
                Err.Clear
            End If
        End If
        On Error GoTo ErroLinha
        
ProximaLinha:
        Set wsRelatorio = Nothing
        Set rngRelatorio = Nothing
        caminhoImg = ""
        
        On Error GoTo ErroGeral
        
    Next linha
    
    logExecucao = logExecucao & vbCrLf & _
                  "Total preparados para revisão: " & totalPreparados & vbCrLf & _
                  "Total ignorados: " & totalIgnorados & vbCrLf & _
                  "Total com erro: " & totalErros & vbCrLf & _
                  "Imagens temporárias apagadas: " & totalLimpados
    
    MsgBox logExecucao, vbInformation, "Envio de relatórios"
    
Finalizar:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    
    Set outApp = Nothing
    Exit Sub

ErroLinha:
    totalErros = totalErros + 1
    
    logExecucao = logExecucao & "- Linha " & linha.Index & ": erro inesperado. " & Err.Description & vbCrLf
    
    ' Tenta apagar imagem temporária mesmo quando der erro na linha
    On Error Resume Next
    If caminhoImg <> "" Then
        If Dir(caminhoImg) <> "" Then Kill caminhoImg
    End If
    On Error GoTo ErroGeral
    
    Err.Clear
    Resume ProximaLinha

ErroGeral:
    MsgBox "Erro geral na execução da macro:" & vbCrLf & Err.Description, vbCritical
    Resume Finalizar

End Sub

' ============================================================
' CRIA E-MAIL E INSERE A IMAGEM DIRETAMENTE NO CORPO
'
' Não usa CID.
' Não usa HTML com <img>.
' Usa o WordEditor do Outlook.
' Mantém .Display para revisão antes do envio.
' ============================================================
Private Function EnviarEmailComImagemNoCorpo( _
    ByVal outApp As Object, _
    ByVal destinatarios As String, _
    ByVal cc As String, _
    ByVal assunto As String, _
    ByVal caminhoImg As String _
) As Boolean

    Dim outMail As Object
    Dim insp As Object
    Dim wdDoc As Object
    Dim rngWord As Object
    Dim rngAssinatura As Object
    Dim rngFinal As Object
    Dim img As Object
    
    Const olFormatHTML As Long = 2
    Const wdCollapseEnd As Long = 0
    Const wdStory As Long = 6
    
    On Error GoTo Erro
    
    If Dir(caminhoImg) = "" Then
        EnviarEmailComImagemNoCorpo = False
        Exit Function
    End If
    
    Set outMail = outApp.CreateItem(0)
    
    With outMail
        .To = destinatarios
        .cc = cc
        .Subject = assunto
        .BodyFormat = olFormatHTML
        
        ' Display é necessário para o Outlook carregar a assinatura automática.
        .Display
        
        Set insp = .GetInspector
        Set wdDoc = insp.WordEditor
        
        ' Captura a assinatura/corpo que o Outlook inseriu automaticamente.
        Set rngAssinatura = wdDoc.Range
        rngAssinatura.WholeStory
        rngAssinatura.Copy
        
        ' Limpa o corpo para montar o relatório do zero.
        wdDoc.Range.Delete
        
        ' Insere o texto inicial.
        Set rngWord = wdDoc.Range(0, 0)
        
        rngWord.InsertAfter "Prezados," & vbCrLf & vbCrLf
        rngWord.InsertAfter "Segue o relatório das " & HorarioRelatorio() & "." & vbCrLf & vbCrLf
        
        rngWord.Collapse wdCollapseEnd
        
        ' Insere a imagem do relatório no corpo do e-mail.
        Set img = wdDoc.InlineShapes.AddPicture( _
            Filename:=caminhoImg, _
            LinkToFile:=False, _
            SaveWithDocument:=True, _
            Range:=rngWord _
        )
        
        ' Ajuste opcional de largura.
        On Error Resume Next
        If img.Width > 650 Then
            img.LockAspectRatio = True
            img.Width = 650
        End If
        On Error GoTo Erro
        
        ' Vai para o final do e-mail.
        Set rngFinal = wdDoc.Range(wdDoc.Content.End - 1, wdDoc.Content.End - 1)
        
        ' Espaço entre imagem e assinatura.
        rngFinal.InsertAfter vbCrLf & vbCrLf
        
        ' Atualiza o range para depois do espaço inserido.
        Set rngFinal = wdDoc.Range(wdDoc.Content.End - 1, wdDoc.Content.End - 1)
        
        ' Cola a assinatura preservando formatação, imagens e links.
        rngFinal.Paste
        
        ' Salva o rascunho para garantir que imagem e assinatura foram embutidas.
        .Save
        
        ' Mantém aberto para revisão.
        .Display
    End With
    
    EnviarEmailComImagemNoCorpo = True
    
Saida:
    Set img = Nothing
    Set rngFinal = Nothing
    Set rngAssinatura = Nothing
    Set rngWord = Nothing
    Set wdDoc = Nothing
    Set insp = Nothing
    Set outMail = Nothing
    Exit Function

Erro:
    EnviarEmailComImagemNoCorpo = False
    Resume Saida

End Function
' ============================================================
' EXPORTA UM RANGE COMO IMAGEM BMP
'
' Estratégia:
' 1. Ativa a planilha do range
' 2. Copia o range como bitmap
' 3. Cria um gráfico temporário
' 4. Cola a imagem no gráfico
' 5. Exporta o gráfico como BMP
' 6. Apaga o gráfico temporário
' ============================================================
Private Function ExportarRangeComoImagem(ByVal rng As Range, ByVal caminhoArquivo As String) As Boolean

    Dim ws As Worksheet
    Dim chartTemp As ChartObject
    Dim largura As Double
    Dim altura As Double
    Dim tentativa As Long
    
    On Error GoTo Erro
    
    Set ws = rng.Worksheet
    
    If ws.Visible <> xlSheetVisible Then
        ExportarRangeComoImagem = False
        Exit Function
    End If
    
    Application.ScreenUpdating = True
    
    ws.Activate
    rng.Select
    DoEvents
    
    largura = rng.Width
    altura = rng.Height
    
    If largura <= 0 Or altura <= 0 Then
        ExportarRangeComoImagem = False
        Exit Function
    End If
    
    Application.CutCopyMode = False
    DoEvents
    
    ' Copia o range como bitmap.
    For tentativa = 1 To 3
    
        On Error Resume Next
        rng.CopyPicture Appearance:=xlScreen, Format:=xlBitmap
        
        If Err.Number = 0 Then
            On Error GoTo Erro
            Exit For
        End If
        
        Err.Clear
        On Error GoTo Erro
        
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
        
    Next tentativa
    
    If tentativa > 3 Then
        ExportarRangeComoImagem = False
        Exit Function
    End If
    
    DoEvents
    Application.Wait Now + TimeValue("00:00:01")
    
    ' Cria gráfico temporário longe da área principal.
    Set chartTemp = ws.ChartObjects.Add( _
        Left:=ws.Range("XFD1").Left - largura - 20, _
        Top:=10, _
        Width:=largura, _
        Height:=altura _
    )
    
    chartTemp.Activate
    DoEvents
    
    chartTemp.Chart.Paste
    
    DoEvents
    Application.Wait Now + TimeValue("00:00:01")
    
    chartTemp.Chart.Export Filename:=caminhoArquivo, FilterName:="BMP"
    
    ExportarRangeComoImagem = (Dir(caminhoArquivo) <> "")
    
Saida:
    On Error Resume Next
    
    Application.CutCopyMode = False
    
    If Not chartTemp Is Nothing Then
        chartTemp.Delete
    End If
    
    Set chartTemp = Nothing
    Set ws = Nothing
    
    Exit Function

Erro:
    ExportarRangeComoImagem = False
    Resume Saida

End Function

' ============================================================
' VERIFICA SE UMA ABA EXISTE
' ============================================================
Private Function WorksheetExiste(ByVal nomeAba As String) As Boolean

    Dim ws As Worksheet
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nomeAba)
    On Error GoTo 0
    
    WorksheetExiste = Not ws Is Nothing
    
    Set ws = Nothing

End Function

' ============================================================
' OBTÉM O ÍNDICE DE UMA COLUNA DA TABELA PELO NOME
' Retorna 0 se não encontrar
' ============================================================
Private Function ObterIndiceColuna(ByVal tbl As ListObject, ByVal nomeColuna As String) As Long

    On Error Resume Next
    ObterIndiceColuna = tbl.ListColumns(nomeColuna).Index
    On Error GoTo 0

End Function

' ============================================================
' VERIFICA SE A LINHA ESTÁ ATIVA
' Aceita: Sim, S, Yes, Y, 1, True, Verdadeiro
' ============================================================
Private Function EhLinhaAtiva(ByVal valor As String) As Boolean

    valor = UCase$(Trim$(valor))
    
    EhLinhaAtiva = _
        valor = "SIM" Or _
        valor = "S" Or _
        valor = "YES" Or _
        valor = "Y" Or _
        valor = "1" Or _
        valor = "TRUE" Or _
        valor = "VERDADEIRO"

End Function

' ============================================================
' LIMPA TEXTO PARA USO EM NOME DE ARQUIVO
' ============================================================
Private Function LimparNomeArquivo(ByVal texto As String) As String

    Dim caracteresInvalidos As Variant
    Dim i As Long
    
    caracteresInvalidos = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    
    LimparNomeArquivo = texto
    
    For i = LBound(caracteresInvalidos) To UBound(caracteresInvalidos)
        LimparNomeArquivo = Replace(LimparNomeArquivo, caracteresInvalidos(i), "_")
    Next i
    
    LimparNomeArquivo = Replace(LimparNomeArquivo, " ", "_")

End Function

' ============================================================
' TESTE ISOLADO DA EXPORTAÇÃO DO RANGE COMO BMP
' Use esta macro apenas para testar se a imagem está sendo gerada
' ============================================================
Sub TestarExportacaoBitmap()

    Dim rng As Range
    Dim caminhoImg As String
    
    ' AJUSTE AQUI PARA TESTE
    Set rng = ThisWorkbook.Worksheets("NOME_DA_ABA").Range("B2:H20")
    
    caminhoImg = Environ$("TEMP") & "\teste_range_bitmap.bmp"
    
    If ExportarRangeComoImagem(rng, caminhoImg) Then
        MsgBox "Imagem gerada com sucesso:" & vbCrLf & caminhoImg, vbInformation
        Shell "explorer.exe """ & caminhoImg & """", vbNormalFocus
    Else
        MsgBox "Falha ao gerar imagem.", vbCritical
    End If

End Sub

' ============================================================
' LIMPEZA OPCIONAL DOS ARQUIVOS TEMPORÁRIOS GERADOS
' Mantida como segurança para apagar BMPs antigos
' ============================================================
Sub LimparImagensTemporariasRelatorios()

    Dim pastaTemp As String
    Dim arquivo As String
    Dim qtd As Long
    
    pastaTemp = Environ$("TEMP") & "\"
    arquivo = Dir(pastaTemp & "relatorio_*.bmp")
    
    Do While arquivo <> ""
        On Error Resume Next
        Kill pastaTemp & arquivo
        
        If Err.Number = 0 Then
            qtd = qtd + 1
        End If
        
        Err.Clear
        On Error GoTo 0
        
        arquivo = Dir()
    Loop
    
    MsgBox qtd & " imagem(ns) temporária(s) apagada(s).", vbInformation

End Sub



