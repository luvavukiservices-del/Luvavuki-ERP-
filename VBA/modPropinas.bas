' =============================================================================
' MÓDULO: modPropinas
' DESCRIÇÃO: Gestão de propinas, pagamentos e dívidas
' VERSÃO: 2026.1
' DATA: 17/07/2026
' =============================================================================

Option Explicit

' =============================================================================
' FUNÇÃO: CriarPropinasAnuais
' DESCRIÇÃO: Cria propinas anuais para o aluno
' PARÂMETROS: IDAluno As Long, ano As Integer, valor As Currency, _
'             plano As String (Anual/Mensal/Trimestral/Semestral)
' RETORNA: Boolean
' =============================================================================
Public Function CriarPropinasAnuais(IDAluno As Long, ano As Integer, _
                                    valor As Currency, plano As String) As Boolean
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    Dim nPropinas As Integer
    Dim valorPropina As Currency
    Dim dataVencimento As Date
    Dim mesInicio As Integer
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblPropinas")
    
    ' Validar dados
    If valor <= 0 Then
        MsgBox "Valor da propina deve ser maior que zero!", vbExclamation
        CriarPropinasAnuais = False
        Exit Function
    End If
    
    ' Determinar número e valor de propinas
    Select Case UCase(plano)
        Case "ANUAL"
            nPropinas = 1
            valorPropina = valor
        Case "MENSAL"
            nPropinas = 10
            valorPropina = valor / 10
        Case "TRIMESTRAL"
            nPropinas = 4
            valorPropina = valor / 4
        Case "SEMESTRAL"
            nPropinas = 2
            valorPropina = valor / 2
        Case Else
            MsgBox "Plano inválido!", vbExclamation
            CriarPropinasAnuais = False
            Exit Function
    End Select
    
    mesInicio = 1
    
    ' Criar propinas
    For i = 1 To nPropinas
        ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        
        ' Calcular data de vencimento
        If plano = "Anual" Then
            dataVencimento = DateSerial(ano, 12, 31)
        Else
            dataVencimento = DateSerial(ano, mesInicio + i - 1, 1) + 30
        End If
        
        ' Inserir propina
        With ws
            .Cells(ultimaLinha, 1).Value = ultimaLinha - 1 ' ID
            .Cells(ultimaLinha, 2).Value = IDAluno
            .Cells(ultimaLinha, 3).Value = UCase(plano)
            .Cells(ultimaLinha, 4).Value = mesInicio + i - 1
            .Cells(ultimaLinha, 5).Value = ano
            .Cells(ultimaLinha, 6).Value = valorPropina
            .Cells(ultimaLinha, 7).Value = 0 ' Desconto
            .Cells(ultimaLinha, 8).Value = 0 ' Multa
            .Cells(ultimaLinha, 9).Value = 0 ' Pago
            .Cells(ultimaLinha, 10).Value = valorPropina ' Dívida (fórmula)
            .Cells(ultimaLinha, 11).Value = dataVencimento
            .Cells(ultimaLinha, 12).Value = "" ' Data Pagamento
            .Cells(ultimaLinha, 13).Value = "Pendente"
            .Cells(ultimaLinha, 14).Value = Now()
        End With
    Next i
    
    Call RegistarOperação(gUsuarioActual, "CRIAR", "tblPropinas", IDAluno, _
                         "Propinas " & plano & " criadas - " & nPropinas & " parcelas")
    
    MsgBox "Propinas criadas com sucesso!" & vbNewLine & _
           "Plano: " & plano & vbNewLine & _
           "Parcelas: " & nPropinas, vbInformation
    
    CriarPropinasAnuais = True
    Exit Function
Erro:
    MsgBox "Erro ao criar propinas: " & Err.Description, vbCritical
    CriarPropinasAnuais = False
End Function

' =============================================================================
' FUNÇÃO: RegistarPagamento
' DESCRIÇÃO: Regista pagamento de propina
' PARÂMETROS: IDPropina As Long, valor As Currency, método As String, _
'             referência As String
' RETORNA: Boolean
' =============================================================================
Public Function RegistarPagamento(IDPropina As Long, valor As Currency, _
                                  método As String, referência As String) As Boolean
    Dim ws As Worksheet
    Dim wsPagamentos As Worksheet
    Dim rng As Range
    Dim ultimaLinha As Long
    Dim dívida As Currency
    Dim pagoPrevio As Currency
    Dim IDAluno As Long
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblPropinas")
    Set wsPagamentos = ThisWorkbook.Sheets("tblPagamentos")
    
    ' Encontrar propina
    Set rng = ws.Range("A:A").Find(IDPropina, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Propina não encontrada!", vbCritical
        RegistarPagamento = False
        Exit Function
    End If
    
    ' Obter dados
    IDAluno = rng.Offset(0, 1).Value
    dívida = rng.Offset(0, 9).Value
    pagoPrevio = rng.Offset(0, 8).Value
    
    ' Validar valor
    If valor <= 0 Then
        MsgBox "Valor deve ser maior que zero!", vbExclamation
        RegistarPagamento = False
        Exit Function
    End If
    
    If valor > dívida Then
        MsgBox "Valor de pagamento (" & valor & ") superior à dívida (" & dívida & ")", vbExclamation
        RegistarPagamento = False
        Exit Function
    End If
    
    ' Actualizar propina
    rng.Offset(0, 8).Value = pagoPrevio + valor
    rng.Offset(0, 9).Value = dívida - valor
    rng.Offset(0, 11).Value = Now()
    
    ' Se propina totalmente paga
    If rng.Offset(0, 9).Value <= 0 Then
        rng.Offset(0, 12).Value = "Pago"
        rng.Offset(0, 11).Value = Date
    Else
        rng.Offset(0, 12).Value = "Parcialmente Pago"
    End If
    
    ' Registar pagamento
    ultimaLinha = wsPagamentos.Cells(wsPagamentos.Rows.Count, 1).End(xlUp).Row + 1
    
    With wsPagamentos
        .Cells(ultimaLinha, 1).Value = ultimaLinha - 1
        .Cells(ultimaLinha, 2).Value = IDPropina
        .Cells(ultimaLinha, 3).Value = IDAluno
        .Cells(ultimaLinha, 4).Value = valor
        .Cells(ultimaLinha, 5).Value = método
        .Cells(ultimaLinha, 6).Value = referência
        .Cells(ultimaLinha, 7).Value = Date
        .Cells(ultimaLinha, 8).Value = Now()
        .Cells(ultimaLinha, 9).Value = gUsuarioActual
    End With
    
    ' Actualizar caixa
    Call ActualizarCaixa(IDAluno, valor, "Entrada", "Propina")
    
    ' Actualizar dashboard
    Call ActualizarDashboard()
    
    ' Gerar recibo
    Call GerarReciboPagamento(ultimaLinha - 1, IDAluno, valor)
    
    Call RegistarOperação(gUsuarioActual, "PAGAMENTO", "tblPropinas", IDPropina, _
                         "Pagamento de " & valor & " registado")
    
    MsgBox "Pagamento registado com sucesso!", vbInformation
    
    RegistarPagamento = True
    Exit Function
Erro:
    MsgBox "Erro ao registar pagamento: " & Err.Description, vbCritical
    RegistarPagamento = False
End Function

' =============================================================================
' FUNÇÃO: CalcularDívida
' DESCRIÇÃO: Calcula total de dívidas do aluno
' PARÂMETROS: IDAluno As Long
' RETORNA: Currency
' =============================================================================
Public Function CalcularDívida(IDAluno As Long) As Currency
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    Dim dívida As Currency
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblPropinas")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    dívida = 0
    
    ' Somar todas as dívidas do aluno
    For i = 2 To ultimaLinha
        If ws.Cells(i, 2).Value = IDAluno Then
            If ws.Cells(i, 12).Value <> "Pago" Then
                dívida = dívida + ws.Cells(i, 9).Value
            End If
        End If
    Next i
    
    CalcularDívida = dívida
    Exit Function
Erro:
    CalcularDívida = 0
End Function

' =============================================================================
' FUNÇÃO: ObterSituaçãoFinanceira
' DESCRIÇÃO: Obtém situação financeira completa do aluno
' PARÂMETROS: IDAluno As Long
' RETORNA: Object (com propriedades)
' =============================================================================
Public Function ObterSituaçãoFinanceira(IDAluno As Long) As Object
    Dim ws As Worksheet
    Dim dicionário As Object
    Dim ultimaLinha As Long
    Dim i As Long
    Dim totalPago As Currency
    Dim totalDívida As Currency
    Dim totalPropinas As Currency
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblPropinas")
    Set dicionário = CreateObject("Scripting.Dictionary")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    totalPago = 0
    totalDívida = 0
    totalPropinas = 0
    
    ' Calcular totais
    For i = 2 To ultimaLinha
        If ws.Cells(i, 2).Value = IDAluno Then
            totalPropinas = totalPropinas + ws.Cells(i, 6).Value
            totalPago = totalPago + ws.Cells(i, 8).Value
            totalDívida = totalDívida + ws.Cells(i, 9).Value
        End If
    Next i
    
    ' Criar dicionário com resultados
    dicionário.Add "TotalPropinas", totalPropinas
    dicionário.Add "TotalPago", totalPago
    dicionário.Add "TotalDívida", totalDívida
    dicionário.Add "Percentagem", IIf(totalPropinas > 0, (totalPago / totalPropinas) * 100, 0)
    dicionário.Add "Estado", IIf(totalDívida = 0, "Pago", "Devedor")
    
    Set ObterSituaçãoFinanceira = dicionário
    Exit Function
Erro:
    Set ObterSituaçãoFinanceira = Nothing
End Function

' =============================================================================
' SUB: GerarMapaDevedores
' DESCRIÇÃO: Gera mapa de alunos devedores
' PARÂMETROS: dataInício As Date, dataFim As Date
' =============================================================================
Public Sub GerarMapaDevedores(dataInício As Date, dataFim As Date)
    Dim ws As Worksheet
    Dim wsAlunos As Worksheet
    Dim wsMapa As Worksheet
    Dim linha As Long
    Dim ultimaLinha As Long
    Dim i As Long
    Dim dívida As Currency
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblPropinas")
    Set wsAlunos = ThisWorkbook.Sheets("tblAlunos")
    
    ' Criar ou limpar folha
    On Error Resume Next
    Set wsMapa = ThisWorkbook.Sheets("MapaDevedores")
    If wsMapa Is Nothing Then
        Set wsMapa = ThisWorkbook.Sheets.Add
        wsMapa.Name = "MapaDevedores"
    Else
        wsMapa.Cells.Clear
    End If
    On Error GoTo Erro
    
    ' Cabeçalhos
    With wsMapa
        .Cells(1, 1).Value = "Número de Processo"
        .Cells(1, 2).Value = "Nome do Aluno"
        .Cells(1, 3).Value = "Turma"
        .Cells(1, 4).Value = "Dívida Total"
        .Cells(1, 5).Value = "Número de Parcelas Atrasadas"
        .Cells(1, 6).Value = "Última Parcela Atrasada"
        .Cells(1, 7).Value = "Data do Relatório"
        
        ' Formatar cabeçalho
        .Range("A1:G1").Font.Bold = True
        .Range("A1:G1").Interior.Color = RGB(192, 0, 0)
        .Range("A1:G1").Font.Color = RGB(255, 255, 255)
    End With
    
    linha = 2
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' Preenchimento de dados
    For i = 2 To ultimaLinha
        If ws.Cells(i, 12).Value <> "Pago" And ws.Cells(i, 12).Value <> "" Then
            dívida = ws.Cells(i, 9).Value
            
            If dívida > 0 Then
                Dim IDAluno As Long
                Dim rngAluno As Range
                IDAluno = ws.Cells(i, 2).Value
                
                Set rngAluno = wsAlunos.Range("A:A").Find(IDAluno, LookIn:=xlValues)
                
                If Not rngAluno Is Nothing Then
                    With wsMapa
                        .Cells(linha, 1).Value = rngAluno.Offset(0, 2).Value
                        .Cells(linha, 2).Value = rngAluno.Offset(0, 4).Value
                        .Cells(linha, 3).Value = rngAluno.Offset(0, 13).Value
                        .Cells(linha, 4).Value = dívida
                        .Cells(linha, 5).Value = 1
                        .Cells(linha, 6).Value = ws.Cells(i, 10).Value
                        .Cells(linha, 7).Value = Date
                    End With
                    linha = linha + 1
                End If
            End If
        End If
    Next i
    
    ' Formatar valores como moeda
    wsMapa.Range("D:D").NumberFormat = "#,##0.00 Kz"
    wsMapa.Columns.AutoFit
    
    MsgBox "Mapa de devedores gerado com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao gerar mapa de devedores: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: GerarMapaPagadores
' DESCRIÇÃO: Gera mapa de alunos pagadores em dia
' PARÂMETROS: dataInício As Date, dataFim As Date
' =============================================================================
Public Sub GerarMapaPagadores(dataInício As Date, dataFim As Date)
    Dim ws As Worksheet
    Dim wsAlunos As Worksheet
    Dim wsMapa As Worksheet
    Dim linha As Long
    Dim ultimaLinha As Long
    Dim i As Long
    Dim totalPago As Currency
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblPropinas")
    Set wsAlunos = ThisWorkbook.Sheets("tblAlunos")
    
    ' Criar ou limpar folha
    On Error Resume Next
    Set wsMapa = ThisWorkbook.Sheets("MapaPagadores")
    If wsMapa Is Nothing Then
        Set wsMapa = ThisWorkbook.Sheets.Add
        wsMapa.Name = "MapaPagadores"
    Else
        wsMapa.Cells.Clear
    End If
    On Error GoTo Erro
    
    ' Cabeçalhos
    With wsMapa
        .Cells(1, 1).Value = "Número de Processo"
        .Cells(1, 2).Value = "Nome do Aluno"
        .Cells(1, 3).Value = "Turma"
        .Cells(1, 4).Value = "Total Pago"
        .Cells(1, 5).Value = "Data Último Pagamento"
        .Cells(1, 6).Value = "Data do Relatório"
        
        ' Formatar cabeçalho
        .Range("A1:F1").Font.Bold = True
        .Range("A1:F1").Interior.Color = RGB(0, 176, 80)
        .Range("A1:F1").Font.Color = RGB(255, 255, 255)
    End With
    
    linha = 2
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' Preenchimento de dados
    For i = 2 To ultimaLinha
        If ws.Cells(i, 12).Value = "Pago" Then
            totalPago = ws.Cells(i, 8).Value
            
            If totalPago > 0 Then
                Dim IDAluno As Long
                Dim rngAluno As Range
                IDAluno = ws.Cells(i, 2).Value
                
                Set rngAluno = wsAlunos.Range("A:A").Find(IDAluno, LookIn:=xlValues)
                
                If Not rngAluno Is Nothing Then
                    With wsMapa
                        .Cells(linha, 1).Value = rngAluno.Offset(0, 2).Value
                        .Cells(linha, 2).Value = rngAluno.Offset(0, 4).Value
                        .Cells(linha, 3).Value = rngAluno.Offset(0, 13).Value
                        .Cells(linha, 4).Value = totalPago
                        .Cells(linha, 5).Value = ws.Cells(i, 11).Value
                        .Cells(linha, 6).Value = Date
                    End With
                    linha = linha + 1
                End If
            End If
        End If
    Next i
    
    ' Formatar valores como moeda
    wsMapa.Range("D:D").NumberFormat = "#,##0.00 Kz"
    wsMapa.Columns.AutoFit
    
    MsgBox "Mapa de pagadores gerado com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao gerar mapa de pagadores: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: ActualizarCaixa (privada)
' DESCRIÇÃO: Actualiza registo na caixa
' PARÂMETROS: IDAluno As Long, valor As Currency, tipo As String, descrição As String
' =============================================================================
Private Sub ActualizarCaixa(IDAluno As Long, valor As Currency, tipo As String, descrição As String)
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    
    Set ws = ThisWorkbook.Sheets("tblCaixa")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    With ws
        .Cells(ultimaLinha, 1).Value = ultimaLinha - 1
        .Cells(ultimaLinha, 2).Value = Date
        .Cells(ultimaLinha, 3).Value = tipo
        .Cells(ultimaLinha, 4).Value = valor
        .Cells(ultimaLinha, 5).Value = descrição
        .Cells(ultimaLinha, 6).Value = IDAluno
        .Cells(ultimaLinha, 7).Value = Now()
        .Cells(ultimaLinha, 8).Value = gUsuarioActual
    End With
End Sub

' =============================================================================
' SUB: ActualizarDashboard (privada)
' DESCRIÇÃO: Actualiza estatísticas do dashboard
' =============================================================================
Private Sub ActualizarDashboard()
    ' Esta sub será chamada para actualizar dashboard
    ' Implementação posterior
End Sub

' =============================================================================
' SUB: GerarReciboPagamento (privada)
' DESCRIÇÃO: Gera recibo de pagamento
' PARÂMETROS: IDPagamento As Long, IDAluno As Long, valor As Currency
' =============================================================================
Private Sub GerarReciboPagamento(IDPagamento As Long, IDAluno As Long, valor As Currency)
    ' Esta sub será chamada para gerar recibo
    ' Implementação posterior
End Sub
