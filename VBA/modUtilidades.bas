' =============================================================================
' MÓDULO: modUtilidades
' DESCRIÇÃO: Funções utilitárias e auxiliares do sistema
' VERSÃO: 2026.1
' DATA: 17/07/2026
' =============================================================================

Option Explicit

' =============================================================================
' FUNÇÃO: FormataValorMoneda
' DESCRIÇÃO: Formata valor como moeda (Kwanza angolano)
' PARÂMETROS: valor As Currency
' RETORNA: String
' =============================================================================
Public Function FormataValorMoneda(valor As Currency) As String
    FormataValorMoneda = Format(valor, "#,##0.00 Kz")
End Function

' =============================================================================
' FUNÇÃO: FormataData
' DESCRIÇÃO: Formata data para padrão DD/MM/AAAA
' PARÂMETROS: data As Date
' RETORNA: String
' =============================================================================
Public Function FormataData(data As Date) As String
    FormataData = Format(data, "DD/MM/AAAA")
End Function

' =============================================================================
' FUNÇÃO: CalculaIdade
' DESCRIÇÃO: Calcula idade a partir de data de nascimento
' PARÂMETROS: dataNascimento As Date
' RETORNA: Integer
' =============================================================================
Public Function CalculaIdade(dataNascimento As Date) As Integer
    Dim idade As Integer
    
    idade = Year(Date) - Year(dataNascimento)
    
    If Month(Date) < Month(dataNascimento) Or _
       (Month(Date) = Month(dataNascimento) And Day(Date) < Day(dataNascimento)) Then
        idade = idade - 1
    End If
    
    CalculaIdade = idade
End Function

' =============================================================================
' FUNÇÃO: VerificaEmail
' DESCRIÇÃO: Verifica se email é válido
' PARÂMETROS: email As String
' RETORNA: Boolean
' =============================================================================
Public Function VerificaEmail(email As String) As Boolean
    Dim patron As String
    Dim objRegex As Object
    
    patron = "^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}$"
    Set objRegex = CreateObject("VBScript.RegExp")
    
    With objRegex
        .Pattern = patron
        .IgnoreCase = True
        .Global = False
    End With
    
    VerificaEmail = objRegex.Test(email)
End Function

' =============================================================================
' FUNÇÃO: VerificaTelefone
' DESCRIÇÃO: Verifica se telefone é válido
' PARÂMETROS: telefone As String
' RETORNA: Boolean
' =============================================================================
Public Function VerificaTelefone(telefone As String) As Boolean
    Dim patron As String
    Dim objRegex As Object
    
    patron = "^(\+244)?9[12345]\d{7}$"
    Set objRegex = CreateObject("VBScript.RegExp")
    
    With objRegex
        .Pattern = patron
        .IgnoreCase = False
        .Global = False
    End With
    
    VerificaTelefone = objRegex.Test(telefone)
End Function

' =============================================================================
' FUNÇÃO: VerificaNIF
' DESCRIÇÃO: Verifica se NIF é válido
' PARÂMETROS: nif As String
' RETORNA: Boolean
' =============================================================================
Public Function VerificaNIF(nif As String) As Boolean
    Dim cleanNIF As String
    Dim i As Integer
    Dim soma As Integer
    Dim digito As Integer
    
    ' Remover pontos e hífen
    cleanNIF = Replace(Replace(nif, ".", ""), "-", "")
    
    ' Verificar se tem 9 dígitos
    If Len(cleanNIF) <> 9 Then
        VerificaNIF = False
        Exit Function
    End If
    
    ' Verificar se são todos números
    If Not IsNumeric(cleanNIF) Then
        VerificaNIF = False
        Exit Function
    End If
    
    ' Validar com algoritmo de verificação
    soma = 0
    For i = 1 To 8
        soma = soma + CInt(Mid(cleanNIF, i, 1)) * (10 - i)
    Next i
    
    digito = (11 - (soma Mod 11))
    If digito >= 10 Then
        digito = 0
    End If
    
    If CInt(Right(cleanNIF, 1)) = digito Then
        VerificaNIF = True
    Else
        VerificaNIF = False
    End If
End Function

' =============================================================================
' FUNÇÃO: IsNumeric
' DESCRIÇÃO: Verifica se string contém apenas números
' PARÂMETROS: texto As String
' RETORNA: Boolean
' =============================================================================
Public Function IsNumeric(texto As String) As Boolean
    On Error Resume Next
    IsNumeric = Not IsError(CLng(texto))
    On Error GoTo 0
End Function

' =============================================================================
' FUNÇÃO: ContaCelulasNãoVazias
' DESCRIÇÃO: Conta número de células não vazias numa coluna
' PARÂMETROS: ws As Worksheet, coluna As Integer
' RETORNA: Long
' =============================================================================
Public Function ContaCelulasNãoVazias(ws As Worksheet, coluna As Integer) As Long
    Dim ultimaLinha As Long
    
    ultimaLinha = ws.Cells(ws.Rows.Count, coluna).End(xlUp).Row
    ContaCelulasNãoVazias = ultimaLinha - 1
End Function

' =============================================================================
' SUB: LimparIntervalo
' DESCRIÇÃO: Limpa um intervalo de células
' PARÂMETROS: rng As Range
' =============================================================================
Public Sub LimparIntervalo(rng As Range)
    On Error Resume Next
    rng.Clear
    On Error GoTo 0
End Sub

' =============================================================================
' SUB: CopiarIntervalo
' DESCRIÇÃO: Copia intervalo de um sheet para outro
' PARÂMETROS: wsOrigem As Worksheet, wsDestino As Worksheet, _
'             rngOrigem As Range, rngDestino As Range
' =============================================================================
Public Sub CopiarIntervalo(wsOrigem As Worksheet, wsDestino As Worksheet, _
                          rngOrigem As Range, rngDestino As Range)
    On Error GoTo Erro
    
    rngOrigem.Copy rngDestino
    
    Exit Sub
Erro:
    MsgBox "Erro ao copiar intervalo: " & Err.Description, vbCritical
End Sub

' =============================================================================
' FUNÇÃO: CalculaPercentagem
' DESCRIÇÃO: Calcula percentagem entre dois valores
' PARÂMETROS: valor As Currency, total As Currency
' RETORNA: Single
' =============================================================================
Public Function CalculaPercentagem(valor As Currency, total As Currency) As Single
    If total = 0 Then
        CalculaPercentagem = 0
    Else
        CalculaPercentagem = (valor / total) * 100
    End If
End Function

' =============================================================================
' FUNÇÃO: SommaIntervalo
' DESCRIÇÃO: Soma valores num intervalo com condição
' PARÂMETROS: rng As Range, condicao As String, valor As Variant
' RETORNA: Currency
' =============================================================================
Public Function SommaIntervalo(rng As Range, condicao As String, valor As Variant) As Currency
    Dim totalSoma As Currency
    Dim cel As Range
    
    totalSoma = 0
    
    For Each cel In rng
        Select Case condicao
            Case "="
                If cel.Value = valor Then
                    totalSoma = totalSoma + cel.Offset(0, 1).Value
                End If
            Case "<>"
                If cel.Value <> valor Then
                    totalSoma = totalSoma + cel.Offset(0, 1).Value
                End If
            Case ">"
                If cel.Value > valor Then
                    totalSoma = totalSoma + cel.Offset(0, 1).Value
                End If
            Case "<"
                If cel.Value < valor Then
                    totalSoma = totalSoma + cel.Offset(0, 1).Value
                End If
        End Select
    Next cel
    
    SommaIntervalo = totalSoma
End Function

' =============================================================================
' SUB: CriarTabelaExcel
' DESCRIÇÃO: Cria tabela formatada no Excel
' PARÂMETROS: ws As Worksheet, rng As Range, nomeTabel As String
' =============================================================================
Public Sub CriarTabelaExcel(ws As Worksheet, rng As Range, nomeTabel As String)
    Dim tbl As ListObject
    
    On Error GoTo Erro
    
    ' Criar tabela
    Set tbl = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    tbl.Name = nomeTabel
    
    ' Formatar
    tbl.TableStyle = "TableStyleMedium9"
    
    Exit Sub
Erro:
    MsgBox "Erro ao criar tabela: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: FormatarCelulaComoMoneda
' DESCRIÇÃO: Formata célula como moeda
' PARÂMETROS: rng As Range
' =============================================================================
Public Sub FormatarCelulaComoMoneda(rng As Range)
    rng.NumberFormat = "#,##0.00 Kz"
End Sub

' =============================================================================
' SUB: FormatarCelulaComData
' DESCRIÇÃO: Formata célula como data
' PARÂMETROS: rng As Range
' =============================================================================
Public Sub FormatarCelulaComData(rng As Range)
    rng.NumberFormat = "dd/mm/yyyy"
End Sub

' =============================================================================
' SUB: MesclarCelulas
' DESCRIÇÃO: Mescla células
' PARÂMETROS: rng As Range, texto As String, alinhamento As String
' =============================================================================
Public Sub MesclarCelulas(rng As Range, texto As String, alinhamento As String)
    With rng
        .Merge
        .Value = texto
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Bold = True
        .Font.Size = 14
    End With
End Sub

' =============================================================================
' FUNÇÃO: ObtemConfiguracao
' DESCRIÇÃO: Obtém valor de configuração
' PARÂMETROS: campo As String
' RETORNA: Variant
' =============================================================================
Public Function ObtemConfiguracao(campo As String) As Variant
    Dim ws As Worksheet
    Dim rng As Range
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblConfiguração")
    Set rng = ws.Columns("A").Find(campo, LookIn:=xlValues)
    
    If Not rng Is Nothing Then
        ObtemConfiguracao = rng.Offset(0, 1).Value
    Else
        ObtemConfiguracao = ""
    End If
    
    Exit Function
Erro:
    ObtemConfiguracao = ""
End Function

' =============================================================================
' SUB: DefinirConfiguracao
' DESCRIÇÃO: Define valor de configuração
' PARÂMETROS: campo As String, valor As Variant
' =============================================================================
Public Sub DefinirConfiguracao(campo As String, valor As Variant)
    Dim ws As Worksheet
    Dim rng As Range
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblConfiguração")
    Set rng = ws.Columns("A").Find(campo, LookIn:=xlValues)
    
    If Not rng Is Nothing Then
        rng.Offset(0, 1).Value = valor
        MsgBox "Configuração actualizada com sucesso!", vbInformation
    Else
        MsgBox "Campo de configuração não encontrado!", vbCritical
    End If
    
    Exit Sub
Erro:
    MsgBox "Erro ao definir configuração: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: LogarErro
' DESCRIÇÃO: Regista erro no ficheiro de log
' PARÂMETROS: modulo As String, funcao As String, mensagem As String
' =============================================================================
Public Sub LogarErro(modulo As String, funcao As String, mensagem As String)
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    
    On Error Resume Next
    
    Set ws = ThisWorkbook.Sheets("tblLogs")
    If ws Is Nothing Then Exit Sub
    
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    With ws
        .Cells(ultimaLinha, 1).Value = ultimaLinha - 1
        .Cells(ultimaLinha, 2).Value = Now()
        .Cells(ultimaLinha, 3).Value = modulo
        .Cells(ultimaLinha, 4).Value = funcao
        .Cells(ultimaLinha, 5).Value = mensagem
        .Cells(ultimaLinha, 6).Value = gUsuarioActual
    End With
    
    On Error GoTo 0
End Sub

' =============================================================================
' SUB: BackupAutomático
' DESCRIÇÃO: Realiza backup automático do ficheiro
' =============================================================================
Public Sub BackupAutomático()
    Dim caminhoBackup As String
    Dim nomeBackup As String
    
    On Error GoTo Erro
    
    caminhoBackup = ThisWorkbook.Path & "\Backups\"
    
    ' Criar pasta se não existir
    If Dir(caminhoBackup, vbDirectory) = "" Then
        MkDir caminhoBackup
    End If
    
    nomeBackup = caminhoBackup & "Backup_" & Format(Now(), "dd_mm_yyyy_hh_mm_ss") & ".xlsm"
    
    ThisWorkbook.SaveCopyAs nomeBackup
    
    Call LogarErro("modUtilidades", "BackupAutomático", "Backup realizado em " & nomeBackup)
    
    Exit Sub
Erro:
    Call LogarErro("modUtilidades", "BackupAutomático", "Erro: " & Err.Description)
End Sub

' =============================================================================
' FUNÇÃO: TempoDecorrido
' DESCRIÇÃO: Calcula tempo decorrido entre duas datas
' PARÂMETROS: dataInicio As Date, dataFim As Date
' RETORNA: String
' =============================================================================
Public Function TempoDecorrido(dataInicio As Date, dataFim As Date) As String
    Dim dias As Integer
    Dim meses As Integer
    Dim anos As Integer
    
    anos = DateDiff("yyyy", dataInicio, dataFim)
    meses = DateDiff("m", DateAdd("yyyy", anos, dataInicio), dataFim)
    dias = DateDiff("d", DateAdd("m", meses, DateAdd("yyyy", anos, dataInicio)), dataFim)
    
    TempoDecorrido = anos & " anos, " & meses & " meses, " & dias & " dias"
End Function

' =============================================================================
' SUB: MostrarMensagemErro
' DESCRIÇÃO: Mostra mensagem de erro formatada
' PARÂMETROS: titulo As String, mensagem As String
' =============================================================================
Public Sub MostrarMensagemErro(titulo As String, mensagem As String)
    MsgBox mensagem, vbCritical, titulo
End Sub

' =============================================================================
' SUB: MostrarMensagemAviso
' DESCRIÇÃO: Mostra mensagem de aviso formatada
' PARÂMETROS: titulo As String, mensagem As String
' =============================================================================
Public Sub MostrarMensagemAviso(titulo As String, mensagem As String)
    MsgBox mensagem, vbExclamation, titulo
End Sub

' =============================================================================
' SUB: MostrarMensagemInfo
' DESCRIÇÃO: Mostra mensagem de informação formatada
' PARÂMETROS: titulo As String, mensagem As String
' =============================================================================
Public Sub MostrarMensagemInfo(titulo As String, mensagem As String)
    MsgBox mensagem, vbInformation, titulo
End Sub
