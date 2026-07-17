# GUIA TÉCNICO - LUVAVUKI SCHOOL ERP 2026

## 📋 ÍNDICE

1. [Arquitetura do Sistema](#arquitetura-do-sistema)
2. [Estrutura de Base de Dados](#estrutura-de-base-de-dados)
3. [Módulos VBA](#módulos-vba)
4. [Autenticação e Segurança](#autenticação-e-segurança)
5. [Automações](#automações)
6. [Relatórios e Gráficos](#relatórios-e-gráficos)
7. [Integração e Exportação](#integração-e-exportação)
8. [Troubleshooting](#troubleshooting)
9. [Optimização](#optimização)

---

## ARQUITETURA DO SISTEMA

### Estrutura Geral

```
Luvavuki_School_ERP.xlsm
│
├── 📊 FOLHAS DE DADOS (Data Layer)
│   ├── tblAlunos
│   ├── tblEncarregados
│   ├── tblTurmas
│   ├── tblMatrículas
│   ├── tblPropinas
│   ├── tblPagamentos
│   ├── tblProfessores
│   ├── tblFuncionários
│   ├── tblSalários
│   ├── tblAvaliações
│   ├── tblFrequência
│   ├── tblBiblioteca
│   ├── tblInventário
│   ├── tblPatrimónio
│   ├── tblFacturas
│   ├── tblRecibos
│   ├── tblCaixa
│   ├── tblUtilizadores
│   ├── tblHistórico
│   └── tblConfiguração
│
├── 🎨 FOLHAS DE INTERFACE (UI Layer)
│   ├── frmLogin
│   ├── frmMenuPrincipal
│   ├── frmDashboard
│   ├── frmAlunos
│   ├── frmMatrículas
│   ├── frmPropinas
│   ├── frmFacturação
│   └── [Outras Interfaces]
│
├── ⚙️ MÓDULOS VBA (Business Logic)
│   ├── modAutenticação
│   ├── modAlunos
│   ├── modMatrículas
│   ├── modPropinas
│   ├── modFacturação
│   ├── modSalários
│   ├── modRelatorios
│   ├── modUtilidades
│   ├── modSegurança
│   └── modAutomações
│
└── 📈 FOLHAS DE RELATÓRIOS
    ├── rptDashboard
    ├── rptFinanceiro
    ├── rptAcadémico
    └── [Outros Relatórios]
```

### Camadas de Arquitetura

#### 1. Camada de Dados (Data Layer)
- Tabelas de armazenamento de dados
- Estruturadas como tabelas Excel com cabeçalhos
- Validação de dados
- Chaves primárias e estrangeiras

#### 2. Camada de Interface (UI Layer)
- Formulários VBA personalizados
- Controles (TextBox, ComboBox, ListBox, etc.)
- Validação de entrada
- Mensagens de erro e confirmação

#### 3. Camada de Lógica de Negócio (Business Logic)
- Módulos VBA com funções
- Processamento de dados
- Cálculos e automações
- Geração de relatórios

#### 4. Camada de Segurança
- Autenticação de utilizadores
- Controlo de acesso (ACL)
- Encriptação de dados sensíveis
- Auditoria e logging

---

## ESTRUTURA DE BASE DE DADOS

### Tabela: tblAlunos

```sql
Column              Type        Size   Constraints
────────────────────────────────────────────────────
IDAluno             Autonumber  PK     Auto-increment
Código              Text        10     Unique
NúmeroProcesso      Text        15     Unique
NúmeroMatrícula     Text        15     Unique
NomeCompleto        Text        100    NOT NULL
DataNascimento      Date               NOT NULL
Género              Text        1      (M/F)
Fotografia          OLE Object         Optional
Email               Text        50     Optional
Telefone            Text        15     Optional
Morada              Text        200    Optional
IDEncarregado       Number             FK
Estado              Text        20     (Activo/Transferido/Desistente/Concluído)
DataMatrícula       Date               NOT NULL
DataSaída           Date               Optional
Observações         Memo               Optional
DataCriação         Date               System
ÚltimaModificação   Date               System
UtilizadorCriação   Text        50     System
UtilizadorModificação Text       50     System
```

### Tabela: tblPropinas

```sql
Column              Type        Size   Constraints
────────────────────────────────────────────────────
IDPropina           Autonumber  PK     Auto-increment
IDAluno             Number             FK(tblAlunos)
Período             Text        20     (Anual/Mensal/Trimestral/Semestral)
Mês                 Number      2      (1-12)
Ano                 Number      4      Ano académico
Valor               Currency           NOT NULL
Desconto            Currency           0.00
Multa               Currency           0.00
Pago                Currency           0.00
Dívida              Currency    Formula
DataVencimento      Date               NOT NULL
DataPagamento       Date               Optional
Estado              Text        20     (Pendente/Pago/Atrasado/Cancelado)
DataCriação         Date               System
```

### Tabela: tblFacturas

```sql
Column              Type        Size   Constraints
────────────────────────────────────────────────────
IDFactura           Autonumber  PK     Auto-increment
NúmeroFactura       Text        20     Unique
Tipo                Text        20     (Factura/Factura-Recibo/Recibo)
DataEmissão         Date               NOT NULL
IDAluno             Number             FK(tblAlunos)
Descrição           Memo               NOT NULL
Valor               Currency           NOT NULL
IVA                 Currency           Auto-calc
Total               Currency           Formula
FormaPagemento      Text        30     (Dinheiro/Cheque/Transf/Crédito)
Referência          Text        50     Optional
ExportadoPDF        Boolean            FALSE
QRCode              Text        200    Generated
Estado              Text        20     (Emitida/Paga/Cancelada)
DataCriação         Date               System
```

### Tabela: tblUtilizadores

```sql
Column              Type        Size   Constraints
────────────────────────────────────────────────────
IDUtilizador        Autonumber  PK     Auto-increment
NomeUtilizador      Text        50     Unique
Senha               Text        256    Encrypted (SHA-256)
Nome                Text        100    NOT NULL
Email               Text        50     Optional
Perfil              Text        30     Admin/Direcção/Secretaria/Tesouraria/Professor/Consulta
Activo              Boolean            TRUE
DataCriação         Date               System
ÚltimoAccesso       DateTime           Optional
DataBloqueio        Date               Optional
TentativasErro      Number             0
```

### Relacionamentos

```
tblAlunos ──→ tblEncarregados (1:N)
tblAlunos ──→ tblMatrículas (1:N)
tblAlunos ──→ tblPropinas (1:N)
tblAlunos ──→ tblFacturas (1:N)
tblAlunos ──→ tblFrequência (1:N)
tblAlunos ──→ tblAvaliações (1:N)

tblTurmas ──→ tblAlunos (1:N) [via tblMatrículas]
tblTurmas ──→ tblProfessores (N:N)
tblTurmas ──→ tblHorários (1:N)

tblProfessores ──→ tblSalários (1:N)
tblFuncionários ──→ tblSalários (1:N)

tblUtilizadores ──→ tblHistórico (1:N)
```

---

## MÓDULOS VBA

### Estrutura de Módulos

#### modAutenticação.bas

```vba
' Módulo de Autenticação e Controlo de Acesso

Public Function VerificarLogin(username As String, password As String) As Boolean
    ' Verifica credenciais do utilizador
    ' Retorna TRUE se válidas, FALSE se inválidas
End Function

Public Function ObterPerfil(username As String) As String
    ' Retorna o perfil do utilizador (Admin, Direcção, etc.)
End Function

Public Sub RegistarAccesso(username As String)
    ' Regista o acesso do utilizador no histórico
End Sub

Public Function VerificarPermissão(perfil As String, módulo As String) As Boolean
    ' Verifica se o perfil tem acesso ao módulo
End Function
```

#### modAlunos.bas

```vba
' Módulo de Gestão de Alunos

Public Function CriarAluno(nome As String, dataNascimento As Date, _
                          género As String, encarregado As Long) As Long
    ' Cria novo registo de aluno
    ' Gera automaticamente código, número de processo e matrícula
End Function

Public Function AtualizarAluno(IDAluno As Long, campo As String, valor As Variant) As Boolean
    ' Actualiza dados do aluno
End Function

Public Function ObterAluno(IDAluno As Long) As Object
    ' Retorna os dados completos do aluno
End Function

Public Function PesquisarAlunos(critério As String, valor As String) As Collection
    ' Pesquisa alunos por critério (nome, processo, turma, etc.)
End Function

Public Sub GerarQRCode(IDAluno As Long)
    ' Gera QR Code com dados do aluno
End Sub

Public Sub GerarNúmeroProcesso() As String
    ' Gera número de processo único
End Sub

Public Sub GerarNúmeroMatrícula() As String
    ' Gera número de matrícula único
End Sub
```

#### modPropinas.bas

```vba
' Módulo de Gestão de Propinas

Public Function CriarPropinasAnuais(IDAluno As Long, ano As Integer, valor As Currency) As Boolean
    ' Cria propinas anuais para o aluno
    ' Pode dividir em 10 ou 12 prestações
End Function

Public Function RegistarPagamento(IDPropina As Long, valor As Currency, _
                                  método As String, referência As String) As Boolean
    ' Regista pagamento de propina
    ' Actualiza automaticamente caixa e dashboard
End Function

Public Function CalcularDívida(IDAluno As Long) As Currency
    ' Calcula total de dívidas do aluno
End Function

Public Function ObterSituaçãoFinanceira(IDAluno As Long) As Object
    ' Retorna situação financeira completa do aluno
End Function

Public Sub GerarMapaDevedores(dataInício As Date, dataFim As Date)
    ' Gera mapa de alunos devedores no período
End Sub

Public Sub GerarMapaPagadores(dataInício As Date, dataFim As Date)
    ' Gera mapa de alunos pagadores no período
End Sub
```

#### modFacturação.bas

```vba
' Módulo de Facturação

Public Function EmitirFactura(IDAluno As Long, descrição As String, _
                              valor As Currency) As String
    ' Emite factura
    ' Retorna número de factura
    ' Gera automaticamente PDF
End Function

Public Function EmitirRecibo(IDPagamento As Long) As String
    ' Emite recibo de pagamento
    ' Inclui QR Code
    ' Retorna número de recibo
End Function

Public Sub AnularFactura(IDFactura As Long)
    ' Anula factura
    ' Cria nota de crédito
    ' Actualiza registos
End Sub

Public Sub ExportarParaPDF(tipo As String, ID As Long)
    ' Exporta documento (factura/recibo) para PDF
End Sub

Public Sub EnviarPorEmail(tipo As String, ID As Long, email As String)
    ' Envia documento por email (opcional)
End Sub
```

#### modSalários.bas

```vba
' Módulo de Gestão de Salários

Public Function CalcularSalário(IDFuncionário As Long, mês As Integer, ano As Integer) As Object
    ' Calcula salário completo do funcionário
    ' Inclui:
    '   - Salário base
    '   - Subsídios
    '   - Horas extras
    '   - Descontos (INSS, IRT, etc.)
    '   - Salário líquido
End Function

Public Function CalcularINSS(salário As Currency) As Currency
    ' Calcula desconto de INSS (%)
End Function

Public Function CalcularIRT(salário As Currency) As Currency
    ' Calcula imposto sobre rendimento do trabalho (%)
End Function

Public Sub GerarFolhaDePagamento(mês As Integer, ano As Integer)
    ' Gera folha de pagamento completa do mês
End Sub

Public Sub GerarReceboSalarial(IDFuncionário As Long, mês As Integer, ano As Integer)
    ' Gera recibo salarial em PDF
End Sub
```

#### modRelatorios.bas

```vba
' Módulo de Geração de Relatórios

Public Sub GerarRelatórioDashboard(período As String)
    ' Gera dashboard com gráficos
End Sub

Public Sub GerarRelatórioFinanceiro(dataInício As Date, dataFim As Date)
    ' Gera relatório financeiro
End Sub

Public Sub GerarRelatórioAcadémico(turma As Long, período As String)
    ' Gera relatório académico
End Sub

Public Sub ExportarRelatorioExcel(relatório As String, dataInício As Date, dataFim As Date)
    ' Exporta relatório para Excel
End Sub

Public Sub ImprimirRelatório(relatório As String)
    ' Imprime relatório
End Sub
```

#### modAutomações.bas

```vba
' Módulo de Automações do Sistema

Public Sub AutomatizarMatrícula(IDAluno As Long, IDTurma As Long)
    ' Automação ao realizar matrícula:
    ' - Cria propinas anuais
    ' - Cria frequência
    ' - Actualiza estatísticas
    ' - Gera recibo
End Sub

Public Sub AutomatizarPagamento(IDPropina As Long)
    ' Automação ao realizar pagamento:
    ' - Gera recibo
    ' - Gera factura
    ' - Actualiza caixa
    ' - Actualiza dashboard
End Sub

Public Sub AutomatizarAvaliação(IDAluno As Long, IDDisciplina As Long)
    ' Automação ao registar avaliação:
    ' - Calcula média
    ' - Actualiza boletim
    ' - Atualiza ranking
End Sub

Public Sub ActualizarDashboard()
    ' Actualiza todos os gráficos do dashboard
End Sub
```

#### modSegurança.bas

```vba
' Módulo de Segurança

Public Function EncriptarSenha(senha As String) As String
    ' Encripta senha usando SHA-256
End Function

Public Function VerificarSenha(senhaInserida As String, senhaArmazenada As String) As Boolean
    ' Verifica se a senha inserida corresponde à armazenada
End Function

Public Sub BloquearUtilizador(IDUtilizador As Long)
    ' Bloqueia utilizador após múltiplas tentativas de login falhadas
End Sub

Public Sub RegistarOperação(utilizador As String, operação As String, tabela As String, _
                           registoID As Long, tipo As String)
    ' Regista todas as operações na tabela de auditoria
End Sub

Public Sub LimparSessão()
    ' Limpa dados de sessão ao sair
End Sub
```

---

## AUTENTICAÇÃO E SEGURANÇA

### Sistema de Login

#### Fluxo de Autenticação

```
1. Utilizador abre ficheiro
   ↓
2. Formulário frmLogin apresentado
   ↓
3. Utilizador insere:
   - Nome de utilizador
   - Senha
   - Selecciona perfil
   ↓
4. Sistema valida credenciais
   ├─ Se válidas:
   │  ├─ Regista acesso
   │  ├─ Carrega permissões
   │  ├─ Abre menu principal
   │  └─ Reseta contador de tentativas
   │
   └─ Se inválidas:
      ├─ Incrementa contador de tentativas
      ├─ Se contador > 3:
      │  ├─ Bloqueia utilizador
      │  └─ Regista tentativa suspeita
      └─ Mostra mensagem de erro
```

### Controlo de Acesso por Perfil

#### Perfil: Administrador
- ✅ Acesso total ao sistema
- ✅ Gestão de utilizadores
- ✅ Configurações globais
- ✅ Backup e restauro
- ✅ Auditoria

#### Perfil: Direcção
- ✅ Dashboard executivo
- ✅ Relatórios
- ✅ Consulta financeira
- ✅ Aprovação de documentos
- ❌ Edição de dados

#### Perfil: Secretaria
- ✅ Gestão de alunos
- ✅ Matrículas
- ✅ Documentação
- ✅ Turmas
- ❌ Gestão financeira

#### Perfil: Tesouraria
- ✅ Gestão financeira
- ✅ Facturação
- ✅ Caixa
- ✅ Conciliação
- ❌ Gestão de alunos

#### Perfil: Professor
- ✅ Frequência
- ✅ Avaliações
- ✅ Boletins
- ✅ Consulta de turmas
- ❌ Edição de dados de alunos

#### Perfil: Consulta
- ✅ Consulta básica
- ✅ Impressão de documentos
- ✅ Consulta de saldos
- ❌ Qualquer edição

### Encriptação de Dados

#### Campos Encriptados
- Senhas (SHA-256)
- NIF
- INSS
- Dados bancários
- Emails

#### Método de Encriptação
```vba
Function SHA256(texto As String) As String
    ' Implementação do algoritmo SHA-256
    ' Retorna hash de 64 caracteres hexadecimais
End Function
```

---

## AUTOMAÇÕES

### Automação na Matrícula

```
Quando um aluno é matriculado:

1. Verificar dados do aluno
2. Criar/Actualizar ficha do aluno
3. Gerar número de matrícula
4. Gerar número de processo
5. Criar QR Code
6. Criar propinas:
   - Plano anual em 10 prestações
   - Com datas de vencimento
7. Criar registo de frequência (0 faltas)
8. Criar registo de avaliações (sem notas)
9. Actualizar:
   - Número de alunos na turma
   - Percentagem de ocupação
   - Dashboard
   - Estatísticas
10. Gerar recibo de matrícula
11. Registar no histórico
```

### Automação no Pagamento

```
Quando um pagamento é realizado:

1. Actualizar propina:
   - Saldo pago
   - Data de pagamento
   - Estado (Pago/Atrasado)
2. Gerar recibo:
   - Com QR Code
   - Com código de verificação
   - Exportar para PDF
3. Gerar factura (se aplicável)
4. Actualizar caixa:
   - Adicionar entrada
   - Saldo actual
5. Actualizar saldo do aluno
6. Verificar se todas as propinas foram pagas
   - Se sim: alterar estado para "Pago"
7. Actualizar Dashboard:
   - Receita diária
   - Receita mensal
   - Dívidas
   - Saldo de caixa
8. Actualizar relatórios
9. Registar no histórico
10. Notificar (opcional):
    - Encarregado (se email configurado)
    - Secretaria
```

### Automação em Avaliações

```
Quando uma avaliação é registada:

1. Inserir nota (0-20)
2. Calcular:
   - Média de testes (se aplicável)
   - Média de provas (se aplicável)
   - Média de exames (se aplicável)
   - Média final (fórmula configurável)
3. Determinar classificação (0-5 valores)
4. Comparar com classe anterior
5. Actualizar ranking:
   - Por disciplina
   - Por turma
   - Por período
6. Gerar relatório de desempenho
7. Identificar alunos com baixo desempenho
8. Actualizar boletim (se período encerrado)
9. Registar no histórico
```

---

## RELATÓRIOS E GRÁFICOS

### Dashboard Executivo

#### Gráficos Implementados

1. **Evolução de Matrículas** (Gráfico de Linha)
   - X: Meses
   - Y: Número de matrículas
   - Série: Anos anteriores vs actual

2. **Receita por Turma** (Gráfico de Barras)
   - X: Turmas
   - Y: Valor receita
   - Ordenado descendente

3. **Receita por Mês** (Gráfico de Coluna)
   - X: Meses
   - Y: Valor receita
   - Com média anual

4. **Taxa de Frequência** (Gráfico de Pizza)
   - Fatias: Presente, Ausente, Justificado

5. **Top Devedores** (Tabela com Gráfico)
   - Top 10 alunos com maior dívida
   - Valores e percentagens

6. **Top Pagadores** (Tabela com Gráfico)
   - Top 10 alunos que mais pagaram
   - Valores e percentagens

### Relatórios Financeiros

#### Relatório de Receitas

```
Período: [Data Inicial] a [Data Final]

RESUMO
─────────────────────────────────────
Total de Receitas:        XXX.XXX,XX
Total de Descontos:       XX.XXX,XX
Total de Multas:          XX.XXX,XX
Receita Líquida:          XXX.XXX,XX

POR TURMA
─────────────────────────────────────
1ª A    XXX.XXX,XX
1ª B    XXX.XXX,XX
2ª A    XXX.XXX,XX
...

POR MÊS
─────────────────────────────────────
Janeiro     XX.XXX,XX
Fevereiro   XX.XXX,XX
...

DEVEDORES
─────────────────────────────────────
Aluno 1     XX.XXX,XX
Aluno 2     XX.XXX,XX
...
```

---

## INTEGRAÇÃO E EXPORTAÇÃO

### Exportar para Excel

```vba
Public Sub ExportarParaExcel(dados As Range, nomeArquivo As String)
    Dim wb As Workbook
    Set wb = Workbooks.Add
    
    ' Copiar dados
    dados.Copy wb.Sheets(1).Range("A1")
    
    ' Formatar
    With wb.Sheets(1)
        .Range("A1").Font.Bold = True
        .Range("A1").Interior.Color = RGB(0, 102, 204)
        .Columns.AutoFit
    End With
    
    ' Guardar
    wb.SaveAs nomeArquivo & ".xlsx"
    wb.Close
End Sub
```

### Exportar para PDF

```vba
Public Sub ExportarParaPDF(rng As Range, nomeArquivo As String)
    rng.ExportAsFixedFormat Type:=xlTypePDF, _
                            Filename:=nomeArquivo & ".pdf", _
                            Quality:=xlQualityStandard, _
                            IncludeDocProperties:=True, _
                            IgnorePrintAreas:=False, _
                            OpenAfterPublish:=False
End Sub
```

---

## TROUBLESHOOTING

### Problemas Comuns

#### 1. Login Não Funciona

**Sintomas**: Mensagem "Credenciais inválidas" mesmo com senha correcta

**Causas Possíveis**:
- Caps Lock activado
- Utilizador bloqueado
- Tabela de utilizadores corrompida

**Solução**:
```vba
' Verificar e reset de utilizador
Sub ResetarUtilizador()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("tblUtilizadores")
    
    ' Encontrar utilizador
    Dim rng As Range
    Set rng = ws.Columns("B").Find(InputBox("Utilizador:"))
    
    If Not rng Is Nothing Then
        rng.Offset(0, 4).Value = 0 ' Reset tentativas
        rng.Offset(0, 5).Value = False ' Desbloquear
        MsgBox "Utilizador resettado"
    End If
End Sub
```

#### 2. Fórmulas Não Funcionam

**Sintomas**: Erros #VALUE!, #REF!, #DIV/0!

**Causas Possíveis**:
- Ligações quebradas
- Dados inválidos
- Fórmulas circulares

**Solução**:
```vba
Sub VerificarFórmulas()
    Dim ws As Worksheet
    Dim cel As Range
    
    For Each ws In ThisWorkbook.Sheets
        For Each cel In ws.UsedRange
            If cel.HasFormula Then
                If cel.Value Like "*#*" Then
                    Debug.Print ws.Name & "!" & cel.Address & " = " & cel.Value
                End If
            End If
        Next cel
    Next ws
End Sub
```

#### 3. Performance Lenta

**Sintomas**: Ficheiro demora muito tempo para carregar/processar

**Causas Possíveis**:
- Muitos dados
- Gráficos pesados
- Cálculos contínuos

**Solução**:
```vba
Sub OptimizarPerformance()
    ' Desactivar cálculos automáticos
    Application.Calculation = xlCalculateManual
    
    ' Ocultar gráficos durante operações
    Dim chrt As Chart
    For Each chrt In ThisWorkbook.Sheets("rptDashboard").ChartObjects
        chrt.Visible = False
    Next chrt
    
    ' ... Executar operações ...
    
    ' Reactivar cálculos
    Application.Calculation = xlCalculateAutomatic
    Application.Calculate
    
    ' Mostrar gráficos
    For Each chrt In ThisWorkbook.Sheets("rptDashboard").ChartObjects
        chrt.Visible = True
    Next chrt
End Sub
```

---

## OPTIMIZAÇÃO

### Best Practices

#### 1. Estrutura de Dados
- ✅ Usar tabelas nomeadas (não ranges)
- ✅ Índices nas colunas frequentemente consultadas
- ✅ Evitar colunas de cálculo redundantes

#### 2. Código VBA
- ✅ Usar Option Explicit
- ✅ Comentar código complexo
- ✅ Reutilizar funções
- ✅ Tratar erros adequadamente

#### 3. Performance
- ✅ Minimizar recálculos
- ✅ Usar arrays em vez de ranges
- ✅ Evitar seleções desnecessárias
- ✅ Comprimir imagens e objetos OLE

#### 4. Segurança
- ✅ Validar todos os inputs
- ✅ Encriptar dados sensíveis
- ✅ Registar todas as operações
- ✅ Fazer backup regularmente

### Verificação de Integridade

```vba
Sub VerificarIntegridade()
    Dim msg As String
    
    ' Verificar tabelas
    On Error Resume Next
    If ThisWorkbook.Sheets("tblAlunos").Range("tblAlunos").Rows.Count = 0 Then
        msg = msg & "⚠️ Tabela de alunos vazia" & vbNewLine
    End If
    
    ' Verificar fórmulas críticas
    If ThisWorkbook.Sheets("rptDashboard").Range("B2").Value Like "*#*" Then
        msg = msg & "⚠️ Erros em fórmulas do dashboard" & vbNewLine
    End If
    
    ' Verificar segurança
    If ThisWorkbook.Sheets("tblUtilizadores").Range("tblUtilizadores").Rows.Count = 0 Then
        msg = msg & "⚠️ Nenhum utilizador configurado" & vbNewLine
    End If
    
    On Error GoTo 0
    
    If msg = "" Then
        MsgBox "✅ Sistema íntegro", vbInformation
    Else
        MsgBox "⚠️ Problemas encontrados:" & vbNewLine & msg, vbWarning
    End If
End Sub
```

---

## MANUTENÇÃO PREVENTIVA

### Checklist Semanal
- [ ] Verificar logs de erro
- [ ] Confirmar backups realizados
- [ ] Monitorar espaço em disco
- [ ] Testar autenticação

### Checklist Mensal
- [ ] Verificar integridade de dados
- [ ] Optimizar performance
- [ ] Revisar relatórios de segurança
- [ ] Actualizar documentação

### Checklist Anual
- [ ] Auditoria completa
- [ ] Teste de recuperação de backup
- [ ] Revisão de arquitectura
- [ ] Planeamento de upgrades

---

## CONTATO TÉCNICO

Para suporte técnico avançado:

📧 **Email Técnico**: tech-support@luvavukiservices.com
📱 **Telefone**: +244 (xxx) xxx-xxxx
🌐 **Portal de Suporte**: support.luvavukiservices.com

---

**Versão do Manual Técnico**: 2026.1
**Data**: Julho 2026
**Compatível com**: Luvavuki School ERP 2026
**Nível de Acesso**: Administrador/Técnico
