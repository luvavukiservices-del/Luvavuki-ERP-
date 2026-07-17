' =============================================================================
' MÓDULO: modMatrículas
' DESCRIÇÃO: Gestão de matrículas e inscrições de alunos
' VERSÃO: 2026.1
' DATA: 17/07/2026
' =============================================================================

Option Explicit

' =============================================================================
' FUNÇÃO: CriarMatrícula
' DESCRIÇÃO: Cria novo registo de matrícula
' PARÂMETROS: IDAluno As Long, IDTurma As Long, ano As Integer, _
'             planoPropina As String
' RETORNA: Boolean
' =============================================================================
Public Function CriarMatrícula(IDAluno As Long, IDTurma As Long, ano As Integer, _
                               planoPropina As String) As Boolean
    Dim ws As Worksheet
    Dim rngAluno As Range
    Dim rngTurma As Range
    Dim ultimaLinha As Long
    Dim valorPropina As Currency
    Dim alunosNaTurma As Integer
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    
    ' Validar aluno
    Set rngAluno = ThisWorkbook.Sheets("tblAlunos").Range("A:A").Find(IDAluno, LookIn:=xlValues)
    If rngAluno Is Nothing Then
        MsgBox "Aluno não encontrado!", vbCritical
        CriarMatrícula = False
        Exit Function
    End If
    
    ' Validar turma
    Set rngTurma = ThisWorkbook.Sheets("tblTurmas").Range("A:A").Find(IDTurma, LookIn:=xlValues)
    If rngTurma Is Nothing Then
        MsgBox "Turma não encontrada!", vbCritical
        CriarMatrícula = False
        Exit Function
    End If
    
    ' Verificar se aluno já está matriculado na turma
    If VerificaMatrículaExistente(IDAluno, IDTurma, ano) Then
        MsgBox "Aluno já está matriculado nesta turma no ano " & ano & "!", vbExclamation
        CriarMatrícula = False
        Exit Function
    End If
    
    ' Obter valor da propina
    valorPropina = ObtemConfiguracao("ValorPropina")
    If valorPropina = 0 Then
        valorPropina = 50000
    End If
    
    ' Inserir matrícula
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    With ws
        .Cells(ultimaLinha, 1).Value = ultimaLinha - 1 ' ID
        .Cells(ultimaLinha, 2).Value = IDAluno
        .Cells(ultimaLinha, 3).Value = IDTurma
        .Cells(ultimaLinha, 4).Value = ano
        .Cells(ultimaLinha, 5).Value = Date ' Data matrícula
        .Cells(ultimaLinha, 6).Value = "Activa"
        .Cells(ultimaLinha, 7).Value = Now()
        .Cells(ultimaLinha, 8).Value = gUsuarioActual
    End With
    
    ' Automação: Criar propinas
    Call CriarPropinasAnuais(IDAluno, ano, valorPropina, planoPropina)
    
    ' Automação: Criar frequência
    Call CriarFrequênciaAluno(IDAluno, IDTurma, ano)
    
    ' Automação: Actualizar turma
    alunosNaTurma = ContaAlunosNaTurma(IDTurma, ano)
    Call ActualizarCapacidadeTurma(IDTurma, alunosNaTurma)
    
    ' Automação: Actualizar aluno
    Call ActualizarAluno(IDAluno, "Estado", "Matriculado")
    
    ' Registar operação
    Call RegistarOperação(gUsuarioActual, "MATRICULA", "tblMatrículas", IDAluno, _
                         "Aluno matriculado na turma " & IDTurma & " - " & ano)
    
    MsgBox "Matrícula realizada com sucesso!" & vbNewLine & _
           "Aluno ID: " & IDAluno & vbNewLine & _
           "Turma: " & IDTurma & vbNewLine & _
           "Ano: " & ano, vbInformation
    
    CriarMatrícula = True
    Exit Function
Erro:
    MsgBox "Erro ao criar matrícula: " & Err.Description, vbCritical
    CriarMatrícula = False
End Function

' =============================================================================
' FUNÇÃO: VerificaMatrículaExistente
' DESCRIÇÃO: Verifica se aluno já tem matrícula
' PARÂMETROS: IDAluno As Long, IDTurma As Long, ano As Integer
' RETORNA: Boolean
' =============================================================================
Private Function VerificaMatrículaExistente(IDAluno As Long, IDTurma As Long, _
                                            ano As Integer) As Boolean
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    VerificaMatrículaExistente = False
    
    For i = 2 To ultimaLinha
        If ws.Cells(i, 2).Value = IDAluno And _
           ws.Cells(i, 3).Value = IDTurma And _
           ws.Cells(i, 4).Value = ano Then
            VerificaMatrículaExistente = True
            Exit Function
        End If
    Next i
End Function

' =============================================================================
' SUB: ContaAlunosNaTurma
' DESCRIÇÃO: Conta número de alunos na turma num ano
' PARÂMETROS: IDTurma As Long, ano As Integer
' RETORNA: Integer
' =============================================================================
Private Function ContaAlunosNaTurma(IDTurma As Long, ano As Integer) As Integer
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    Dim contador As Integer
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    contador = 0
    For i = 2 To ultimaLinha
        If ws.Cells(i, 3).Value = IDTurma And ws.Cells(i, 4).Value = ano Then
            contador = contador + 1
        End If
    Next i
    
    ContaAlunosNaTurma = contador
End Function

' =============================================================================
' SUB: ActualizarCapacidadeTurma
' DESCRIÇÃO: Actualiza capacidade da turma
' PARÂMETROS: IDTurma As Long, novoTotal As Integer
' =============================================================================
Private Sub ActualizarCapacidadeTurma(IDTurma As Long, novoTotal As Integer)
    Dim ws As Worksheet
    Dim rng As Range
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblTurmas")
    Set rng = ws.Range("A:A").Find(IDTurma, LookIn:=xlValues)
    
    If Not rng Is Nothing Then
        rng.Offset(0, 4).Value = novoTotal
    End If
    
    Exit Sub
Erro:
    ' Ignorar erro silenciosamente
End Sub

' =============================================================================
' SUB: CriarFrequênciaAluno
' DESCRIÇÃO: Cria registo de frequência para o aluno
' PARÂMETROS: IDAluno As Long, IDTurma As Long, ano As Integer
' =============================================================================
Private Sub CriarFrequênciaAluno(IDAluno As Long, IDTurma As Long, ano As Integer)
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblFrequência")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    With ws
        .Cells(ultimaLinha, 1).Value = ultimaLinha - 1
        .Cells(ultimaLinha, 2).Value = IDAluno
        .Cells(ultimaLinha, 3).Value = IDTurma
        .Cells(ultimaLinha, 4).Value = ano
        .Cells(ultimaLinha, 5).Value = 0 ' Faltas
        .Cells(ultimaLinha, 6).Value = 0 ' Justificações
        .Cells(ultimaLinha, 7).Value = Date
    End With
    
    Exit Sub
Erro:
    ' Ignorar erro silenciosamente
End Sub

' =============================================================================
' FUNÇÃO: AtualizarMatrícula
' DESCRIÇÃO: Actualiza dados de matrícula
' PARÂMETROS: IDMatrícula As Long, campo As String, valor As Variant
' RETORNA: Boolean
' =============================================================================
Public Function AtualizarMatrícula(IDMatrícula As Long, campo As String, _
                                   valor As Variant) As Boolean
    Dim ws As Worksheet
    Dim rng As Range
    Dim coluna As Integer
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    Set rng = ws.Range("A:A").Find(IDMatrícula, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Matrícula não encontrada!", vbCritical
        AtualizarMatrícula = False
        Exit Function
    End If
    
    Select Case LCase(campo)
        Case "estado": coluna = 6
        Case Else
            AtualizarMatrícula = False
            Exit Function
    End Select
    
    rng.Offset(0, coluna - 1).Value = valor
    
    Call RegistarOperação(gUsuarioActual, "ACTUALIZAR", "tblMatrículas", IDMatrícula, _
                         campo & " = " & valor)
    
    AtualizarMatrícula = True
    Exit Function
Erro:
    MsgBox "Erro ao actualizar matrícula: " & Err.Description, vbCritical
    AtualizarMatrícula = False
End Function

' =============================================================================
' SUB: CancelMatrícula
' DESCRIÇÃO: Cancela matrícula de aluno
' PARÂMETROS: IDMatrícula As Long
' =============================================================================
Public Sub CancelMatrícula(IDMatrícula As Long)
    Dim ws As Worksheet
    Dim rng As Range
    Dim resposta As VbMsgBoxResult
    
    On Error GoTo Erro
    
    resposta = MsgBox("Tem certeza que deseja cancelar esta matrícula?", vbYesNo + vbQuestion)
    
    If resposta = vbNo Then Exit Sub
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    Set rng = ws.Range("A:A").Find(IDMatrícula, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Matrícula não encontrada!", vbCritical
        Exit Sub
    End If
    
    rng.Offset(0, 5).Value = "Cancelada"
    rng.Offset(0, 6).Value = Now()
    
    Call RegistarOperação(gUsuarioActual, "CANCELAR", "tblMatrículas", IDMatrícula, _
                         "Matrícula cancelada")
    
    MsgBox "Matrícula cancelada com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao cancelar matrícula: " & Err.Description, vbCritical
End Sub

' =============================================================================
' FUNÇÃO: ListarMatrículasPorTurma
' DESCRIÇÃO: Lista todas as matrículas de uma turma num ano
' PARÂMETROS: IDTurma As Long, ano As Integer
' RETORNA: Collection
' =============================================================================
Public Function ListarMatrículasPorTurma(IDTurma As Long, ano As Integer) As Collection
    Dim ws As Worksheet
    Dim col As New Collection
    Dim ultimaLinha As Long
    Dim i As Long
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To ultimaLinha
        If ws.Cells(i, 3).Value = IDTurma And ws.Cells(i, 4).Value = ano Then
            col.Add ws.Cells(i, 2).Value ' Adicionar ID do aluno
        End If
    Next i
    
    Set ListarMatrículasPorTurma = col
End Function

' =============================================================================
' FUNÇÃO: ListarMatrículasPorAluno
' DESCRIÇÃO: Lista todas as matrículas de um aluno
' PARÂMETROS: IDAluno As Long
' RETORNA: Collection
' =============================================================================
Public Function ListarMatrículasPorAluno(IDAluno As Long) As Collection
    Dim ws As Worksheet
    Dim col As New Collection
    Dim ultimaLinha As Long
    Dim i As Long
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To ultimaLinha
        If ws.Cells(i, 2).Value = IDAluno Then
            col.Add ws.Cells(i, 1).Value ' Adicionar ID da matrícula
        End If
    Next i
    
    Set ListarMatrículasPorAluno = col
End Function

' =============================================================================
' SUB: GerarEstatísticasMatrículas
' DESCRIÇÃO: Gera estatísticas de matrículas
' PARÂMETROS: ano As Integer
' =============================================================================
Public Sub GerarEstatísticasMatrículas(ano As Integer)
    Dim ws As Worksheet
    Dim wsEstat As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    Dim totalMatriculas As Integer
    Dim totalActivas As Integer
    Dim totalCanceladas As Integer
    Dim turmasUnicas As Collection
    Dim j As Integer
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    
    ' Criar ou limpar folha
    On Error Resume Next
    Set wsEstat = ThisWorkbook.Sheets("EstatísticasMatrículas")
    If wsEstat Is Nothing Then
        Set wsEstat = ThisWorkbook.Sheets.Add
        wsEstat.Name = "EstatísticasMatrículas"
    Else
        wsEstat.Cells.Clear
    End If
    On Error GoTo Erro
    
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' Calcular totais
    totalMatriculas = 0
    totalActivas = 0
    totalCanceladas = 0
    
    For i = 2 To ultimaLinha
        If ws.Cells(i, 4).Value = ano Then
            totalMatriculas = totalMatriculas + 1
            If ws.Cells(i, 6).Value = "Activa" Then
                totalActivas = totalActivas + 1
            ElseIf ws.Cells(i, 6).Value = "Cancelada" Then
                totalCanceladas = totalCanceladas + 1
            End If
        End If
    Next i
    
    ' Apresentar estatísticas
    With wsEstat
        .Cells(1, 1).Value = "ESTATÍSTICAS DE MATRÍCULAS - ANO " & ano
        .Cells(1, 1).Font.Bold = True
        .Cells(1, 1).Font.Size = 14
        
        .Cells(3, 1).Value = "Total de Matrículas:"
        .Cells(3, 2).Value = totalMatriculas
        
        .Cells(4, 1).Value = "Matrículas Activas:"
        .Cells(4, 2).Value = totalActivas
        
        .Cells(5, 1).Value = "Matrículas Canceladas:"
        .Cells(5, 2).Value = totalCanceladas
        
        .Cells(6, 1).Value = "Taxa de Activas:"
        .Cells(6, 2).Value = IIf(totalMatriculas > 0, (totalActivas / totalMatriculas) * 100, 0) & "%"
        
        .Cells(7, 1).Value = "Data do Relatório:"
        .Cells(7, 2).Value = Date
    End With
    
    MsgBox "Estatísticas geradas com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao gerar estatísticas: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: ExportarMatrículasParaExcel
' DESCRIÇÃO: Exporta matrículas para ficheiro Excel
' PARÂMETROS: IDTurma As Long, ano As Integer
' =============================================================================
Public Sub ExportarMatrículasParaExcel(IDTurma As Long, ano As Integer)
    Dim ws As Worksheet
    Dim wsAlunos As Worksheet
    Dim wbNova As Workbook
    Dim linha As Long
    Dim ultimaLinha As Long
    Dim i As Long
    Dim caminhoGuardar As String
    Dim rngAluno As Range
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblMatrículas")
    Set wsAlunos = ThisWorkbook.Sheets("tblAlunos")
    Set wbNova = Workbooks.Add
    
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' Cabeçalhos
    With wbNova.Sheets(1)
        .Cells(1, 1).Value = "Número de Processo"
        .Cells(1, 2).Value = "Nome do Aluno"
        .Cells(1, 3).Value = "Género"
        .Cells(1, 4).Value = "Data de Matrícula"
        .Cells(1, 5).Value = "Estado"
        
        ' Formatar cabeçalho
        .Range("A1:E1").Font.Bold = True
        .Range("A1:E1").Interior.Color = RGB(0, 102, 204)
        .Range("A1:E1").Font.Color = RGB(255, 255, 255)
    End With
    
    linha = 2
    
    ' Preenchimento de dados
    For i = 2 To ultimaLinha
        If ws.Cells(i, 3).Value = IDTurma And ws.Cells(i, 4).Value = ano Then
            Set rngAluno = wsAlunos.Range("A:A").Find(ws.Cells(i, 2).Value, LookIn:=xlValues)
            
            If Not rngAluno Is Nothing Then
                With wbNova.Sheets(1)
                    .Cells(linha, 1).Value = rngAluno.Offset(0, 2).Value
                    .Cells(linha, 2).Value = rngAluno.Offset(0, 4).Value
                    .Cells(linha, 3).Value = rngAluno.Offset(0, 6).Value
                    .Cells(linha, 4).Value = ws.Cells(i, 5).Value
                    .Cells(linha, 5).Value = ws.Cells(i, 6).Value
                End With
                linha = linha + 1
            End If
        End If
    Next i
    
    ' Guardar
    caminhoGuardar = ThisWorkbook.Path & "\Matrículas_Turma" & IDTurma & "_" & ano & ".xlsx"
    wbNova.SaveAs caminhoGuardar
    wbNova.Close
    
    MsgBox "Matrículas exportadas para: " & caminhoGuardar, vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao exportar matrículas: " & Err.Description, vbCritical
End Sub
