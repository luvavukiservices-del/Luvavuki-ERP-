' =============================================================================
' MÓDULO: modAlunos
' DESCRIÇÃO: Gestão de alunos - CRUD e operações relacionadas
' VERSÃO: 2026.1
' DATA: 17/07/2026
' =============================================================================

Option Explicit

' =============================================================================
' FUNÇÃO: CriarAluno
' DESCRIÇÃO: Cria novo registo de aluno
' PARÂMETROS: nome As String, dataNascimento As Date, género As String, _
'             encarregado As Long
' RETORNA: Long (ID do aluno criado)
' =============================================================================
Public Function CriarAluno(nome As String, dataNascimento As Date, _
                          género As String, IDEncarregado As Long) As Long
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim IDAluno As Long
    Dim codigo As String
    Dim nProcesso As String
    Dim nMatricula As String
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    
    ' Validar dados
    If Trim(nome) = "" Then
        MsgBox "Nome do aluno é obrigatório!", vbExclamation
        CriarAluno = 0
        Exit Function
    End If
    
    If dataNascimento >= Date Then
        MsgBox "Data de nascimento inválida!", vbExclamation
        CriarAluno = 0
        Exit Function
    End If
    
    If UCase(género) <> "M" And UCase(género) <> "F" Then
        MsgBox "Género deve ser M ou F!", vbExclamation
        CriarAluno = 0
        Exit Function
    End If
    
    ' Encontrar última linha
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    IDAluno = ultimaLinha - 1
    
    ' Gerar códigos
    codigo = GerarCódigoAluno()
    nProcesso = GerarNúmeroProcesso()
    nMatricula = GerarNúmeroMatrícula()
    
    ' Inserir dados
    With ws
        .Cells(ultimaLinha, 1).Value = IDAluno
        .Cells(ultimaLinha, 2).Value = codigo
        .Cells(ultimaLinha, 3).Value = nProcesso
        .Cells(ultimaLinha, 4).Value = nMatricula
        .Cells(ultimaLinha, 5).Value = nome
        .Cells(ultimaLinha, 6).Value = dataNascimento
        .Cells(ultimaLinha, 7).Value = UCase(género)
        .Cells(ultimaLinha, 11).Value = IDEncarregado
        .Cells(ultimaLinha, 12).Value = "Activo"
        .Cells(ultimaLinha, 13).Value = Date
        .Cells(ultimaLinha, 17).Value = Now()
        .Cells(ultimaLinha, 18).Value = Now()
        .Cells(ultimaLinha, 19).Value = gUsuarioActual
        .Cells(ultimaLinha, 20).Value = gUsuarioActual
    End With
    
    ' Registar operação
    Call RegistarOperação(gUsuarioActual, "CRIAR", "tblAlunos", IDAluno, _
                         "Novo aluno: " & nome)
    
    MsgBox "Aluno criado com sucesso!" & vbNewLine & _
           "Código: " & codigo & vbNewLine & _
           "Processo: " & nProcesso & vbNewLine & _
           "Matrícula: " & nMatricula, vbInformation
    
    CriarAluno = IDAluno
    Exit Function
Erro:
    MsgBox "Erro ao criar aluno: " & Err.Description, vbCritical
    CriarAluno = 0
End Function

' =============================================================================
' FUNÇÃO: ActualizarAluno
' DESCRIÇÃO: Actualiza dados do aluno
' PARÂMETROS: IDAluno As Long, campo As String, valor As Variant
' RETORNA: Boolean
' =============================================================================
Public Function ActualizarAluno(IDAluno As Long, campo As String, valor As Variant) As Boolean
    Dim ws As Worksheet
    Dim rng As Range
    Dim coluna As Integer
    Dim valorAnterior As Variant
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    Set rng = ws.Range("A:A").Find(IDAluno, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Aluno não encontrado!", vbCritical
        ActualizarAluno = False
        Exit Function
    End If
    
    ' Mapear campo para coluna
    Select Case LCase(campo)
        Case "nome": coluna = 5
        Case "datanascimento": coluna = 6
        Case "genero": coluna = 7
        Case "email": coluna = 8
        Case "telefone": coluna = 9
        Case "morada": coluna = 10
        Case "estado": coluna = 12
        Case "observacoes": coluna = 16
        Case Else
            MsgBox "Campo inválido!", vbExclamation
            ActualizarAluno = False
            Exit Function
    End Select
    
    ' Guardar valor anterior
    valorAnterior = rng.Offset(0, coluna - 1).Value
    
    ' Actualizar valor
    rng.Offset(0, coluna - 1).Value = valor
    rng.Offset(0, 17).Value = Now()
    rng.Offset(0, 19).Value = gUsuarioActual
    
    ' Registar operação
    Call RegistarOperação(gUsuarioActual, "ACTUALIZAR", "tblAlunos", IDAluno, _
                         campo & ": " & valorAnterior & " -> " & valor)
    
    ActualizarAluno = True
    Exit Function
Erro:
    MsgBox "Erro ao actualizar aluno: " & Err.Description, vbCritical
    ActualizarAluno = False
End Function

' =============================================================================
' FUNÇÃO: ObterAluno
' DESCRIÇÃO: Obtém todos os dados do aluno
' PARÂMETROS: IDAluno As Long
' RETORNA: Variant (array com dados)
' =============================================================================
Public Function ObterAluno(IDAluno As Long) As Variant
    Dim ws As Worksheet
    Dim rng As Range
    Dim dados() As Variant
    Dim i As Integer
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    Set rng = ws.Range("A:A").Find(IDAluno, LookIn:=xlValues)
    
    If rng Is Nothing Then
        ObterAluno = Null
        Exit Function
    End If
    
    ReDim dados(1 To 20)
    For i = 1 To 20
        dados(i) = rng.Offset(0, i - 1).Value
    Next i
    
    ObterAluno = dados
    Exit Function
Erro:
    ObterAluno = Null
End Function

' =============================================================================
' FUNÇÃO: PesquisarAlunos
' DESCRIÇÃO: Pesquisa alunos por critério
' PARÂMETROS: critério As String, valor As String
' RETORNA: Collection (alunos encontrados)
' =============================================================================
Public Function PesquisarAlunos(critério As String, valor As String) As Collection
    Dim ws As Worksheet
    Dim col As New Collection
    Dim rng As Range
    Dim ultimaLinha As Long
    Dim i As Long
    Dim encontrados As Integer
    Dim colunaBusca As Integer
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' Mapear critério para coluna
    Select Case LCase(critério)
        Case "nome": colunaBusca = 5
        Case "processo": colunaBusca = 3
        Case "matricula": colunaBusca = 4
        Case "turma": colunaBusca = 14
        Case "telefone": colunaBusca = 9
        Case Else
            colunaBusca = 5
    End Select
    
    encontrados = 0
    
    ' Pesquisar
    For i = 2 To ultimaLinha
        If InStr(1, UCase(ws.Cells(i, colunaBusca).Value), UCase(valor), vbTextCompare) > 0 Then
            col.Add ws.Cells(i, 1).Value
            encontrados = encontrados + 1
        End If
    Next i
    
    Set PesquisarAlunos = col
    Exit Function
Erro:
    Set PesquisarAlunos = New Collection
End Function

' =============================================================================
' FUNÇÃO: GerarCódigoAluno
' DESCRIÇÃO: Gera código único para aluno
' RETORNA: String
' =============================================================================
Public Function GerarCódigoAluno() As String
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim código As String
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    código = "ALU" & Format(Year(Date), "00") & Format(ultimaLinha, "00000")
    GerarCódigoAluno = código
End Function

' =============================================================================
' FUNÇÃO: GerarNúmeroProcesso
' DESCRIÇÃO: Gera número de processo único
' RETORNA: String
' =============================================================================
Public Function GerarNúmeroProcesso() As String
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim nProcesso As String
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    nProcesso = Format(Year(Date), "0000") & Format(Month(Date), "00") & Format(ultimaLinha, "00000")
    GerarNúmeroProcesso = nProcesso
End Function

' =============================================================================
' FUNÇÃO: GerarNúmeroMatrícula
' DESCRIÇÃO: Gera número de matrícula único
' RETORNA: String
' =============================================================================
Public Function GerarNúmeroMatrícula() As String
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim nMatricula As String
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    nMatricula = "MAT" & Format(Year(Date), "0000") & Format(ultimaLinha, "000000")
    GerarNúmeroMatrícula = nMatricula
End Function

' =============================================================================
' SUB: GenerarQRCode
' DESCRIÇÃO: Gera QR Code com dados do aluno
' PARÂMETROS: IDAluno As Long
' =============================================================================
Public Sub GerarQRCode(IDAluno As Long)
    Dim ws As Worksheet
    Dim rng As Range
    Dim dados As String
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    Set rng = ws.Range("A:A").Find(IDAluno, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Aluno não encontrado!", vbCritical
        Exit Sub
    End If
    
    ' Construir dados para QR
    dados = rng.Offset(0, 1).Value & "|" & _
            rng.Offset(0, 2).Value & "|" & _
            rng.Offset(0, 4).Value
    
    ' Guardar QR Code gerado (simplificado)
    rng.Offset(0, 15).Value = "QR:" & dados
    
    MsgBox "QR Code gerado com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao gerar QR Code: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: ListarAlunos
' DESCRIÇÃO: Lista todos os alunos numa tabela
' =============================================================================
Public Sub ListarAlunos()
    Dim ws As Worksheet
    Dim wsLista As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    
    ' Criar ou limpar folha de listagem
    On Error Resume Next
    Set wsLista = ThisWorkbook.Sheets("ListaAlunos")
    If wsLista Is Nothing Then
        Set wsLista = ThisWorkbook.Sheets.Add
        wsLista.Name = "ListaAlunos"
    Else
        wsLista.Cells.Clear
    End If
    On Error GoTo Erro
    
    ' Copiar cabeçalhos
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ws.Range("A1:T1").Copy wsLista.Range("A1")
    
    ' Copiar dados
    ws.Range("A2:T" & ultimaLinha).Copy wsLista.Range("A2")
    
    ' Formatar
    With wsLista.Range("A1:T1")
        .Font.Bold = True
        .Interior.Color = RGB(0, 102, 204)
        .Font.Color = RGB(255, 255, 255)
    End With
    
    wsLista.Columns.AutoFit
    
    MsgBox "Lista de alunos gerada com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao listar alunos: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: ExportarAlunos
' DESCRIÇÃO: Exporta alunos para Excel
' =============================================================================
Public Sub ExportarAlunos()
    Dim ws As Worksheet
    Dim wbNova As Workbook
    Dim ultimaLinha As Long
    Dim caminhoGuardar As String
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    Set wbNova = Workbooks.Add
    
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' Copiar dados
    ws.Range("A1:T" & ultimaLinha).Copy wbNova.Sheets(1).Range("A1")
    
    ' Formatar
    With wbNova.Sheets(1)
        .Range("A1:T1").Font.Bold = True
        .Range("A1:T1").Interior.Color = RGB(0, 102, 204)
        .Range("A1:T1").Font.Color = RGB(255, 255, 255)
        .Columns.AutoFit
    End With
    
    ' Guardar
    caminhoGuardar = ThisWorkbook.Path & "\Alunos_" & Format(Date, "ddmmyyyy") & ".xlsx"
    wbNova.SaveAs caminhoGuardar
    wbNova.Close
    
    MsgBox "Alunos exportados para: " & caminhoGuardar, vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao exportar alunos: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: EliminarAluno
' DESCRIÇÃO: Elimina registo de aluno (soft delete)
' PARÂMETROS: IDAluno As Long
' =============================================================================
Public Sub EliminarAluno(IDAluno As Long)
    Dim ws As Worksheet
    Dim rng As Range
    Dim resposta As VbMsgBoxResult
    
    On Error GoTo Erro
    
    resposta = MsgBox("Tem certeza que deseja eliminar este aluno?", vbYesNo + vbQuestion)
    
    If resposta = vbNo Then Exit Sub
    
    Set ws = ThisWorkbook.Sheets("tblAlunos")
    Set rng = ws.Range("A:A").Find(IDAluno, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Aluno não encontrado!", vbCritical
        Exit Sub
    End If
    
    ' Marcar como eliminado (soft delete)
    rng.Offset(0, 11).Value = "Eliminado"
    rng.Offset(0, 17).Value = Now()
    rng.Offset(0, 19).Value = gUsuarioActual
    
    Call RegistarOperação(gUsuarioActual, "ELIMINAR", "tblAlunos", IDAluno, "Aluno eliminado")
    
    MsgBox "Aluno eliminado com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao eliminar aluno: " & Err.Description, vbCritical
End Sub
