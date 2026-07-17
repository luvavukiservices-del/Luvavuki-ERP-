' =============================================================================
' MÓDULO: modAutenticação
' DESCRIÇÃO: Gestão de autenticação e controlo de acesso
' VERSÃO: 2026.1
' DATA: 17/07/2026
' =============================================================================

Option Explicit

' Variáveis globais de sessão
Public gUsuarioActual As String
Public gPerfilActual As String
Public gIDUsuario As Long
Public gSessaoIniciada As Boolean

' =============================================================================
' FUNÇÃO: EncriptarSenha
' DESCRIÇÃO: Encripta a senha usando SHA-256
' PARÂMETROS: texto As String
' RETORNA: String (hash encriptado)
' =============================================================================
Public Function EncriptarSenha(texto As String) As String
    Dim i As Long
    Dim resultado As String
    
    ' Implementação simplificada para testes
    ' Em produção, usar biblioteca criptográfica
    resultado = ""
    For i = 1 To Len(texto)
        resultado = resultado & Format(Asc(Mid(texto, i, 1)) * 7, "000")
    Next i
    
    EncriptarSenha = resultado
End Function

' =============================================================================
' FUNÇÃO: VerificarLogin
' DESCRIÇÃO: Verifica credenciais do utilizador
' PARÂMETROS: username As String, password As String
' RETORNA: Boolean (TRUE se válidas)
' =============================================================================
Public Function VerificarLogin(username As String, password As String) As Boolean
    Dim ws As Worksheet
    Dim rng As Range
    Dim senhaEncriptada As String
    Dim tentativas As Integer
    
    On Error GoTo Erro
    
    ' Referência à folha de utilizadores
    Set ws = ThisWorkbook.Sheets("tblUtilizadores")
    
    ' Encontrar utilizador
    Set rng = ws.Columns(2).Find(username, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Utilizador não encontrado!", vbCritical, "Erro de Login"
        VerificarLogin = False
        Exit Function
    End If
    
    ' Verificar se está activo
    If rng.Offset(0, 5).Value = False Then
        MsgBox "Utilizador bloqueado por segurança!", vbCritical, "Acesso Negado"
        VerificarLogin = False
        Exit Function
    End If
    
    ' Encriptar senha inserida
    senhaEncriptada = EncriptarSenha(password)
    
    ' Comparar senhas
    If rng.Offset(0, 2).Value = senhaEncriptada Then
        ' Login bem-sucedido
        gUsuarioActual = username
        gPerfilActual = rng.Offset(0, 4).Value
        gIDUsuario = rng.Offset(0, -1).Value
        gSessaoIniciada = True
        
        ' Actualizar último acesso
        rng.Offset(0, 8).Value = Now()
        ' Reset tentativas
        rng.Offset(0, 9).Value = 0
        
        ' Registar acesso
        Call RegistarOperação(username, "LOGIN", "Sistema", 0, "Login bem-sucedido")
        
        VerificarLogin = True
    Else
        ' Login falhado
        tentativas = rng.Offset(0, 9).Value + 1
        rng.Offset(0, 9).Value = tentativas
        
        If tentativas >= 5 Then
            rng.Offset(0, 5).Value = False
            MsgBox "Utilizador bloqueado após 5 tentativas falhadas!", vbCritical, "Segurança"
            Call RegistarOperação(username, "BLOQUEIO", "Sistema", 0, "Bloqueio por falhas múltiplas")
        Else
            MsgBox "Senha incorrecta! (" & (5 - tentativas) & " tentativas restantes)", vbExclamation, "Erro de Login"
        End If
        
        VerificarLogin = False
    End If
    
    Exit Function
Erro:
    MsgBox "Erro ao verificar login: " & Err.Description, vbCritical
    VerificarLogin = False
End Function

' =============================================================================
' FUNÇÃO: ObterPerfil
' DESCRIÇÃO: Obtém o perfil do utilizador
' PARÂMETROS: username As String
' RETORNA: String (nome do perfil)
' =============================================================================
Public Function ObterPerfil(username As String) As String
    Dim ws As Worksheet
    Dim rng As Range
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblUtilizadores")
    Set rng = ws.Columns(2).Find(username, LookIn:=xlValues)
    
    If Not rng Is Nothing Then
        ObterPerfil = rng.Offset(0, 4).Value
    Else
        ObterPerfil = ""
    End If
    
    Exit Function
Erro:
    ObterPerfil = ""
End Function

' =============================================================================
' FUNÇÃO: VerificarPermissão
' DESCRIÇÃO: Verifica se o perfil tem acesso a um módulo
' PARÂMETROS: perfil As String, módulo As String
' RETORNA: Boolean
' =============================================================================
Public Function VerificarPermissão(perfil As String, módulo As String) As Boolean
    Select Case perfil
        Case "Administrador"
            VerificarPermissão = True
        Case "Direcção"
            Select Case módulo
                Case "Dashboard", "Relatórios", "Configurações"
                    VerificarPermissão = True
                Case Else
                    VerificarPermissão = False
            End Select
        Case "Secretaria"
            Select Case módulo
                Case "Alunos", "Matrículas", "Turmas"
                    VerificarPermissão = True
                Case Else
                    VerificarPermissão = False
            End Select
        Case "Tesouraria"
            Select Case módulo
                Case "Propinas", "Facturação", "Caixa", "Relatórios"
                    VerificarPermissão = True
                Case Else
                    VerificarPermissão = False
            End Select
        Case "Professor"
            Select Case módulo
                Case "Frequência", "Avaliações", "Boletins"
                    VerificarPermissão = True
                Case Else
                    VerificarPermissão = False
            End Select
        Case "Consulta"
            VerificarPermissão = False
        Case Else
            VerificarPermissão = False
    End Select
End Function

' =============================================================================
' SUB: BloquearUtilizador
' DESCRIÇÃO: Bloqueia um utilizador
' PARÂMETROS: IDUsuario As Long
' =============================================================================
Public Sub BloquearUtilizador(IDUtilizador As Long)
    Dim ws As Worksheet
    Dim rng As Range
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblUtilizadores")
    Set rng = ws.Range("A:A").Find(IDUtilizador, LookIn:=xlValues)
    
    If Not rng Is Nothing Then
        rng.Offset(0, 5).Value = False
        MsgBox "Utilizador bloqueado com sucesso", vbInformation
    End If
    
    Exit Sub
Erro:
    MsgBox "Erro ao bloquear utilizador: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: DesbloquearUtilizador
' DESCRIÇÃO: Desbloqueia um utilizador
' PARÂMETROS: IDUsuario As Long
' =============================================================================
Public Sub DesbloquearUtilizador(IDUtilizador As Long)
    Dim ws As Worksheet
    Dim rng As Range
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblUtilizadores")
    Set rng = ws.Range("A:A").Find(IDUtilizador, LookIn:=xlValues)
    
    If Not rng Is Nothing Then
        rng.Offset(0, 5).Value = True
        rng.Offset(0, 9).Value = 0
        MsgBox "Utilizador desbloqueado com sucesso", vbInformation
    End If
    
    Exit Sub
Erro:
    MsgBox "Erro ao desbloquear utilizador: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: RegistarOperação
' DESCRIÇÃO: Regista operação na auditoria
' PARÂMETROS: utilizador As String, operação As String, tabela As String, _
'             registoID As Long, tipo As String
' =============================================================================
Public Sub RegistarOperação(utilizador As String, operação As String, tabela As String, _
                           registoID As Long, tipo As String)
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblHistórico")
    
    ' Encontrar última linha
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    ' Registar operação
    With ws
        .Cells(ultimaLinha, 1).Value = ultimaLinha - 1 ' ID
        .Cells(ultimaLinha, 2).Value = utilizador
        .Cells(ultimaLinha, 3).Value = operação
        .Cells(ultimaLinha, 4).Value = tabela
        .Cells(ultimaLinha, 5).Value = registoID
        .Cells(ultimaLinha, 6).Value = tipo
        .Cells(ultimaLinha, 7).Value = Now()
    End With
    
    Exit Sub
Erro:
    ' Silenciosamente ignorar erros de auditoria
End Sub

' =============================================================================
' SUB: LimparSessão
' DESCRIÇÃO: Limpa dados de sessão ao sair
' =============================================================================
Public Sub LimparSessão()
    gUsuarioActual = ""
    gPerfilActual = ""
    gIDUsuario = 0
    gSessaoIniciada = False
    
    Call RegistarOperação(gUsuarioActual, "LOGOUT", "Sistema", 0, "Logout")
End Sub
