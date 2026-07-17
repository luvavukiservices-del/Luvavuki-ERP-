# IMPLEMENTAÇÃO - LUVAVUKI SCHOOL ERP 2026

## 📋 FASES DE DESENVOLVIMENTO

### FASE 1: Estrutura Base do Excel (Semana 1)
- [x] Criar folhas de dados (tblAlunos, tblPropinas, etc.)
- [x] Criar tabelas Excel com cabeçalhos
- [x] Configurar validação de dados
- [ ] Implementar segurança de folhas

### FASE 2: Autenticação e Menu (Semana 1-2)
- [ ] Criar formulário de Login (frmLogin)
- [ ] Implementar módulo de autenticação (modAutenticação)
- [ ] Criar Menu Principal (frmMenuPrincipal)
- [ ] Configurar permissões por perfil

### FASE 3: Módulo de Alunos (Semana 2-3)
- [ ] Criar interface de Alunos (frmAlunos)
- [ ] Implementar CRUD de alunos
- [ ] Geração automática de códigos
- [ ] Integração com QR Code
- [ ] Geração de cartões escolares

### FASE 4: Módulo de Matrículas (Semana 3)
- [ ] Criar interface de Matrículas (frmMatrículas)
- [ ] Automação de matrícula
- [ ] Ligação com propinas
- [ ] Ligação com frequência

### FASE 5: Módulo de Propinas (Semana 4)
- [ ] Criar interface de Propinas (frmPropinas)
- [ ] Gestão de pagamentos
- [ ] Cálculo de dívidas
- [ ] Geração de mapas de devedores

### FASE 6: Módulo de Facturação (Semana 5)
- [ ] Criar interface de Facturação (frmFacturação)
- [ ] Emissão de facturas
- [ ] Geração de recibos
- [ ] Exportação para PDF

### FASE 7: Dashboard e Relatórios (Semana 6-7)
- [ ] Criar Dashboard Executivo
- [ ] Implementar gráficos dinâmicos
- [ ] Criação de relatórios
- [ ] Exportação de dados

### FASE 8: Recursos Humanos (Semana 8)
- [ ] Módulo de Professores
- [ ] Módulo de Funcionários
- [ ] Gestão de Salários
- [ ] Folha de Pagamento

### FASE 9: Académico (Semana 9)
- [ ] Módulo de Avaliações
- [ ] Geração de Boletins
- [ ] Emissão de Pautas
- [ ] Cálculo de médias

### FASE 10: Outros Módulos (Semana 10-11)
- [ ] Biblioteca
- [ ] Inventário
- [ ] Património
- [ ] Frequência

### FASE 11: Otimização e Testes (Semana 12)
- [ ] Testes de funcionalidade
- [ ] Otimização de performance
- [ ] Testes de segurança
- [ ] Geração de versão final

---

## 🗂️ ESTRUTURA DO FICHEIRO EXCEL

### Folhas de Dados (Data Layer)

```
┌─────────────────────────────────┐
│ LUVAVUKI_SCHOOL_ERP.XLSM        │
├─────────────────────────────────┤
│                                  │
├─ 📊 DADOS                        │
│  ├─ tblAlunos                   │
│  ├─ tblEncarregados             │
│  ├─ tblTurmas                   │
│  ├─ tblMatrículas               │
│  ├─ tblPropinas                 │
│  ├─ tblPagamentos               │
│  ├─ tblProfessores              │
│  ├─ tblFuncionários             │
│  ├─ tblSalários                 │
│  ├─ tblAvaliações               │
│  ├─ tblFrequência               │
│  ├─ tblFacturas                 │
│  ├─ tblRecibos                  │
│  ├─ tblCaixa                    │
│  ├─ tblUtilizadores             │
│  ├─ tblHistórico                │
│  └─ tblConfiguração             │
│                                  │
├─ 🎨 INTERFACES                   │
│  ├─ frmLogin                    │
│  ├─ frmMenuPrincipal            │
│  ├─ frmDashboard                │
│  ├─ frmAlunos                   │
│  ├─ frmMatrículas               │
│  ├─ frmPropinas                 │
│  ├─ frmFacturação               │
│  ├─ frmSalários                 │
│  ├─ frmRelatorios               │
│  └─ [Outras Interfaces]         │
│                                  │
├─ 📈 RELATÓRIOS                   │
│  ├─ rptDashboard                │
│  ├─ rptFinanceiro               │
│  ├─ rptAcadémico                │
│  └─ [Outros Relatórios]         │
│                                  │
└─ ⚙️ CONFIGURAÇÃO                 │
   ├─ Validações                  │
   ├─ Listas Dinâmicas            │
   └─ Constantes                  │
```

---

## 🔧 TABELAS DE DADOS - ESTRUTURA DETALHADA

### tblAlunos

| Coluna | Tipo | Validação | Nota |
|--------|------|-----------|------|
| IDAluno | Autonumber | - | Chave Primária |
| Código | Text | Único | Gerado automaticamente |
| NúmeroProcesso | Text | Único | Gerado automaticamente |
| NúmeroMatrícula | Text | Único | Gerado automaticamente |
| NomeCompleto | Text | Obrigatório | - |
| DataNascimento | Date | Obrigatório | Formato DD/MM/AAAA |
| Género | Text | M/F | - |
| Fotografia | OLE Object | - | Imagem JPEG/PNG |
| Email | Text | Email | - |
| Telefone | Text | - | - |
| Morada | Text | - | - |
| IDEncarregado | Number | FK | Referência tblEncarregados |
| Estado | Text | Activo/Transferido/Desistente/Concluído | - |
| DataMatrícula | Date | - | - |
| Observações | Memo | - | - |

### tblPropinas

| Coluna | Tipo | Validação | Nota |
|--------|------|-----------|------|
| IDPropina | Autonumber | - | Chave Primária |
| IDAluno | Number | FK | Referência tblAlunos |
| Período | Text | Anual/Mensal/Trimestral/Semestral | - |
| Mês | Number | 1-12 | - |
| Ano | Number | >=2020 | Ano académico |
| Valor | Currency | >0 | Montante base |
| Desconto | Currency | >=0 | Desconto aplicado |
| Multa | Currency | >=0 | Multa por atraso |
| Pago | Currency | >=0 | Valor pago |
| Dívida | Currency | Fórmula | (Valor+Multa-Pago) |
| DataVencimento | Date | - | - |
| DataPagamento | Date | - | Quando foi pago |
| Estado | Text | Pendente/Pago/Atrasado/Cancelado | - |

### tblFacturas

| Coluna | Tipo | Validação | Nota |
|--------|------|-----------|------|
| IDFactura | Autonumber | - | Chave Primária |
| NúmeroFactura | Text | Único | Numeração automática |
| Tipo | Text | Factura/Factura-Recibo/Recibo | - |
| DataEmissão | Date | - | Hoje |
| IDAluno | Number | FK | Referência tblAlunos |
| Descrição | Memo | Obrigatório | Detalhes |
| Valor | Currency | >0 | Valor base |
| IVA | Currency | Fórmula | Percentagem |
| Total | Currency | Fórmula | Valor+IVA |
| FormaPagemento | Text | Dinheiro/Cheque/Transf/Crédito | - |
| Referência | Text | - | Nº de referência |
| ExportadoPDF | Boolean | - | Flag de exportação |
| Estado | Text | Emitida/Paga/Cancelada | - |

### tblUtilizadores

| Coluna | Tipo | Validação | Nota |
|--------|------|-----------|------|
| IDUtilizador | Autonumber | - | Chave Primária |
| NomeUtilizador | Text | Único | Username |
| Senha | Text | - | SHA-256 Encriptada |
| Nome | Text | Obrigatório | Nome completo |
| Email | Text | Email | - |
| Perfil | Text | Admin/Direcção/Secretaria/Tesouraria/Professor/Consulta | - |
| Activo | Boolean | - | TRUE por padrão |
| DataCriação | Date | - | Hoje |
| ÚltimoAccesso | DateTime | - | Actualizado no login |
| TentativasErro | Number | 0-5 | Contador de tentativas |

### tblConfiguração

| Campo | Valor |
|-------|-------|
| NomeEscola | Escola X |
| Morada | Endereço |
| Telefone | +244 xxx-xxxx |
| Email | escola@email.com |
| NIF | xxx.xxx.xxx |
| LogótipoPath | Path/to/logo.png |
| ValorMatrícula | 100.000,00 |
| ValorPropina | 50.000,00 |
| MulhaAtrasoDiária | 500,00 |
| PercentagemINSS | 8% |
| PercentagemIRT | 10% |
| MêsInício | Janeiro |
| MêsFim | Dezembro |

---

## 🔐 AUTENTICAÇÃO - IMPLEMENTAÇÃO

### Credenciais Padrão (para testes)

| Utilizador | Senha | Perfil | Notas |
|------------|-------|--------|-------|
| admin | admin2026 | Administrador | Mudar na 1ª utilização |
| director | director2026 | Direcção | - |
| secretary | secretary2026 | Secretaria | - |
| treasurer | treasurer2026 | Tesouraria | - |
| teacher | teacher2026 | Professor | - |
| viewer | viewer2026 | Consulta | - |

### Código de Login (VBA)

```vba
' Módulo: modAutenticação
' Função: VerificarLogin

Public Function VerificarLogin(username As String, password As String) As Boolean
    Dim ws As Worksheet
    Dim rng As Range
    Dim senhaEncriptada As String
    
    ' Referência à folha de utilizadores
    Set ws = ThisWorkbook.Sheets("tblUtilizadores")
    
    ' Encontrar utilizador
    Set rng = ws.Columns("B").Find(username)
    
    If rng Is Nothing Then
        MsgBox "Utilizador não encontrado", vbCritical
        Exit Function
    End If
    
    ' Verificar se está activo
    If rng.Offset(0, 5).Value = False Then
        MsgBox "Utilizador bloqueado", vbCritical
        Exit Function
    End If
    
    ' Encriptar senha inserida
    senhaEncriptada = EncriptarSenha(password)
    
    ' Comparar senhas
    If rng.Offset(0, 2).Value = senhaEncriptada Then
        ' Login bem-sucedido
        ' Actualizar último acesso
        rng.Offset(0, 8).Value = Now()
        ' Reset tentativas
        rng.Offset(0, 9).Value = 0
        
        VerificarLogin = True
    Else
        ' Login falhado
        rng.Offset(0, 9).Value = rng.Offset(0, 9).Value + 1
        
        If rng.Offset(0, 9).Value >= 5 Then
            rng.Offset(0, 5).Value = False
            MsgBox "Utilizador bloqueado por segurança", vbCritical
        Else
            MsgBox "Senha incorrecta", vbCritical
        End If
        
        VerificarLogin = False
    End If
End Function

' Função: EncriptarSenha
Public Function EncriptarSenha(texto As String) As String
    ' Implementação SHA-256
    ' Retorna hash de 64 caracteres
    ' [Código de encriptação]
End Function
```

---

## 🎨 FORMULÁRIOS - ESTRUTURA

### frmLogin

**Elementos**:
- TextBox: Utilizador
- PasswordField: Senha
- ComboBox: Perfil
- CommandButton: Login
- CommandButton: Limpar
- Image: Logótipo

**Eventos**:
- BtnLogin_Click: Validar e fazer login
- BtnLimpar_Click: Limpar campos
- UserForm_Initialize: Carregar perfis

### frmMenuPrincipal

**Botões** (Organized em grupos):

```
┌─────────────────────────────┐
│  LUVAVUKI SCHOOL ERP 2026   │
├─────────────────────────────┤
│                              │
│ 🏠 MENU PRINCIPAL           │
│                              │
│ [Dashboard]  [Alunos]       │
│ [Matrículas] [Turmas]       │
│ [Propinas]   [Facturação]   │
│ [Tesouraria] [Caixa]        │
│ [Bancos]     [Professores]  │
│ [Funcionários][Salários]    │
│ [Biblioteca] [Inventário]   │
│ [Património] [Horários]     │
│ [Frequência] [Avaliações]   │
│ [Boletins]   [Pautas]       │
│ [Relatórios] [Configurações]│
│ [Utilizadores][Backup]      │
│ [Ajuda]      [Sair]         │
│                              │
└─────────────────────────────┘
```

---

## 📊 DASHBOARD - COMPONENTES

### Indicadores Principais

```
┌──────────────────────────────────────┐
│  DASHBOARD EXECUTIVO                │
├──────────────────────────────────────┤
│                                      │
│  Total Alunos: 245    Novas: 12     │
│  Receita Hoje: 50.000  Mensal: 1.2M │
│  Dívidas: 200.000      Caixa: 500K  │
│                                      │
│  ┌──────────────┐ ┌───────────────┐ │
│  │ Evolução     │ │ Receita por   │ │
│  │ Matrículas   │ │ Turma         │ │
│  │ (Gráfico)    │ │ (Gráfico)     │ │
│  └──────────────┘ └───────────────┘ │
│                                      │
│  ┌──────────────┐ ┌───────────────┐ │
│  │ Taxa de      │ │ Top Devedores │ │
│  │ Frequência   │ │ (Tabela)      │ │
│  │ (Gráfico)    │ │               │ │
│  └──────────────┘ └───────────────┘ │
│                                      │
└──────────────────────────────────────┘
```

### Gráficos

1. **Evolução de Matrículas** - Gráfico de Linha
2. **Receita por Turma** - Gráfico de Barras
3. **Receita por Mês** - Gráfico de Coluna
4. **Taxa de Frequência** - Gráfico de Pizza
5. **Top 10 Devedores** - Tabela com valores

---

## 🔄 AUTOMAÇÕES CRÍTICAS

### Automação 1: Nova Matrícula

```vba
Sub AutomatizarMatrícula(IDAluno As Long, IDTurma As Long)
    ' 1. Verificar dados
    ' 2. Criar/Actualizar ficha
    ' 3. Gerar números
    ' 4. Criar propinas
    ' 5. Criar frequência
    ' 6. Actualizar estatísticas
    ' 7. Gerar recibo
    ' 8. Actualizar dashboard
End Sub
```

### Automação 2: Novo Pagamento

```vba
Sub AutomatizarPagamento(IDPropina As Long, valor As Currency)
    ' 1. Registar pagamento
    ' 2. Gerar recibo
    ' 3. Actualizar caixa
    ' 4. Actualizar saldo do aluno
    ' 5. Verificar se todas as propinas foram pagas
    ' 6. Actualizar dashboard
    ' 7. Actualizar relatórios
End Sub
```

### Automação 3: Nova Avaliação

```vba
Sub AutomatizarAvaliação(IDAluno As Long, nota As Integer)
    ' 1. Registar nota
    ' 2. Calcular média
    ' 3. Determinar classificação
    ' 4. Actualizar ranking
    ' 5. Gerar relatório de desempenho
    ' 6. Actualizar boletim
End Sub
```

---

## 📝 CRONOGRAMA

### Semana 1
- [ ] Estrutura base de folhas
- [ ] Tabelas de dados
- [ ] Validações

### Semana 2
- [ ] Sistema de Login
- [ ] Autenticação
- [ ] Menu Principal

### Semana 3-4
- [ ] Módulo de Alunos
- [ ] Módulo de Matrículas
- [ ] Módulo de Propinas

### Semana 5-6
- [ ] Facturação
- [ ] Dashboard
- [ ] Relatórios

### Semana 7-8
- [ ] Recursos Humanos
- [ ] Salários

### Semana 9-10
- [ ] Académico
- [ ] Biblioteca
- [ ] Inventário

### Semana 11-12
- [ ] Testes
- [ ] Optimização
- [ ] Versão Final

---

## ✅ CHECKLIST DE IMPLEMENTAÇÃO

### Fase 1: Estrutura
- [ ] Criar folhas de dados
- [ ] Configurar tabelas
- [ ] Criar tabela de utilizadores
- [ ] Criar tabela de configuração

### Fase 2: Segurança
- [ ] Implementar login
- [ ] Criar módulo de autenticação
- [ ] Configurar permissões
- [ ] Implementar auditoria

### Fase 3: Interface
- [ ] Criar formulários
- [ ] Validar inputs
- [ ] Configurar eventos
- [ ] Testar navegação

### Fase 4: Lógica de Negócio
- [ ] Implementar CRUD para alunos
- [ ] Implementar automações
- [ ] Criar cálculos
- [ ] Gerar relatórios

### Fase 5: Testes
- [ ] Testes de funcionalidade
- [ ] Testes de performance
- [ ] Testes de segurança
- [ ] Testes de usabilidade

### Fase 6: Entrega
- [ ] Documentação final
- [ ] Manual de utilizador
- [ ] Guia técnico
- [ ] Backup inicial

---

## 📞 STATUS

**Data de Início**: 17 de Julho de 2026
**Status Atual**: Iniciando Implementação
**Próximo Passo**: Criar estrutura base do Excel

---

**Versão do Plano**: 2026.1
**Responsável**: Luvavuki Services
**Contacto**: eduardopedroluvavuki@gmail.com
