# ESPECIFICAÇÕES TÉCNICAS - LUVAVUKI SCHOOL ERP 2026

## 1. IDENTIDADE VISUAL

### Nome do Sistema
- **Luvavuki School ERP**
- Deve aparecer em todas as interfaces do sistema

### Design
- Moderno e profissional
- Cores institucionais (a definir)
- Ícones profissionais
- Menu lateral intuitivo
- Navegação clara e responsiva

### Elementos Visuais
- Logótipo institucional
- Assinatura digital
- Carimbo digital
- QR Code integrado

---

## 2. AUTENTICAÇÃO E SEGURANÇA

### Sistema de Login

#### Perfis de Utilizador
1. **Administrador**
   - Acesso total ao sistema
   - Gestão de utilizadores
   - Configurações globais
   - Backup e restauro

2. **Direcção**
   - Visualização de dashboard executivo
   - Acesso a relatórios
   - Aprovação de documentos
   - Consulta financeira

3. **Secretaria**
   - Gestão de alunos
   - Matrículas
   - Documentação escolar
   - Turmas e horários

4. **Tesouraria**
   - Gestão financeira
   - Recebimento de propinas
   - Emissão de facturas
   - Conciliação bancária

5. **Professor**
   - Registar frequência
   - Inserir avaliações
   - Visualizar turmas
   - Gerar boletins

6. **Consulta**
   - Visualizar informações básicas
   - Gerar recibos
   - Consultar saldos
   - Imprimir documentos

### Medidas de Segurança
- Encriptação de senhas
- Histórico de acessos
- Registo de alterações por utilizador
- Bloqueio de alterações indevidas
- Auditoria completa
- Protecção contra eliminação acidental

---

## 3. MÓDULO DE ALUNOS

### Dados Cadastrais
- Nome completo
- Data de nascimento
- Género
- Fotografia
- QR Code
- Código automático
- Número de Processo automático
- Número de Matrícula automático
- Email
- Telefone
- Morada
- Encarregado de educação
- Histórico completo

### Estados
- Activo
- Transferido
- Desistente
- Concluído

### Funcionalidades
- Pesquisa avançada (Nome, Processo, Classe, Turma, Telefone, Encarregado)
- Actualização automática de todos os módulos
- Exportação de dados
- Impressão de cartão escolar

---

## 4. MÓDULO DE ENCARREGADOS DE EDUCAÇÃO

### Dados Cadastrais
- Nome completo
- Parentesco
- Telefone (múltiplos)
- Email
- Morada
- Profissão
- Ligação automática aos alunos

### Funcionalidades
- Consulta de informações do aluno
- Acesso a boletins
- Consulta de saldos

---

## 5. MÓDULO DE TURMAS

### Separação por Período
- Iniciação
- 1ª Classe
- 2ª Classe
- ...
- 13ª Classe

### Informações por Turma
- Número de alunos
- Número de rapazes
- Número de raparigas
- Professor Director
- Sala
- Turno (Matutino/Vespertino/Nocturno)
- Capacidade
- Percentagem de ocupação
- Lista de alunos

### Funcionalidades
- Gestão de turmas
- Atribuição de professores
- Controlo de capacidade
- Gráficos de ocupação

---

## 6. MÓDULO DE MATRÍCULAS

### Processo Automático
Quando uma matrícula é realizada, o sistema automaticamente:
- Cria ficha do aluno
- Cria propinas anuais
- Cria registo de frequência
- Cria histórico de matrícula
- Actualiza dashboard
- Actualiza estatísticas
- Actualiza número de alunos na turma
- Gera número de matrícula
- Gera número de processo

### Documentos
- Recibo de matrícula
- Factura de matrícula
- Comprovativo de matrícula

---

## 7. MÓDULO DE PROPINAS

### Planos
- Plano Anual
- Plano Mensal
- Plano Trimestral
- Plano Semestral

### Gestão Financeira
- Pagamentos
- Dívidas
- Descontos
- Multas por atraso
- Bolsas de estudo
- Situação financeira por aluno

### Relatórios Automáticos
- Resumo Mensal por Turma
- Resumo Mensal por Classe
- Resumo Mensal Geral
- Resumo Anual por Turma
- Resumo Anual Geral
- Mapa de Devedores
- Mapa de Pagadores
- Receita por Turma
- Receita por Classe
- Receita por Mês
- Receita por Ano
- Análise comparativa

### Actualização em Tempo Real
Todos os dados actualizam automaticamente

---

## 8. MÓDULO DE FACTURAÇÃO

### Documentos
- Factura
- Factura-Recibo
- Recibo
- Nota de Crédito

### Funcionalidades
- Numeração automática
- Exportação automática em PDF
- Impressão
- Envio por email (opcional)
- Logótipo institucional
- Assinatura
- Carimbo digital
- QR Code

### Campos
- Número da factura
- Data
- Cliente
- Descrição de serviços
- Valor
- Imposto
- Total
- Forma de pagamento
- Referência bancária

---

## 9. MÓDULO DE RECIBOS

### Características
- Design profissional
- QR Code
- Código de verificação
- Exportação automática em PDF
- Logótipo
- Assinatura
- Carimbo digital
- Dados do aluno
- Dados da propina
- Método de pagamento
- Data de pagamento
- Saldo anterior
- Saldo actual

---

## 10. MÓDULO DE CAIXA

### Movimentos
- Entradas (Receitas)
- Saídas (Despesas)
- Transferências

### Saldos
- Saldo Diário
- Saldo Mensal
- Saldo Anual
- Saldo Acumulado

### Funcionalidades
- Actualização automática
- Fluxo de caixa
- Movimentos por data
- Movimentos por tipo
- Reconciliação
- Exportação

---

## 11. MÓDULO DE TESOURARIA

### Receitas
- Propinas
- Matrículas
- Outras receitas

### Despesas
- Salários
- Fornecedores
- Manutenção
- Outras despesas

### Funcionalidades
- Gestão de receitas
- Gestão de despesas
- Transferências bancárias
- Conciliação com bancos
- Relatórios financeiros

---

## 12. MÓDULO DE BANCOS

### Informações
- Nome do banco
- Número de conta
- IBAN
- Saldo bancário
- Últimos movimentos

### Funcionalidades
- Múltiplas contas bancárias
- Reconciliação automática
- Histórico de movimentos
- Extracto bancário

---

## 13. MÓDULO DE PROFESSORES

### Dados Cadastrais
- Nome completo
- Fotografia
- Data de nascimento
- Género
- Email
- Telefone
- NIF
- INSS
- Qualificações

### Dados Profissionais
- Disciplinas leccionadas
- Turmas atribuídas
- Horário de trabalho
- Salário base
- Subsídios
- Contrato

### Funcionalidades
- Cadastro completo
- Histórico de alterações
- Gestão de horários
- Cálculo de salário

---

## 14. MÓDULO DE FUNCIONÁRIOS

### Dados Cadastrais
- Nome completo
- Data de nascimento
- Género
- Email
- Telefone
- NIF
- INSS

### Dados Profissionais
- Categoria
- Departamento
- Função
- Salário base
- Subsídios
- Tipo de contrato
- Data de contratação

### Funcionalidades
- Cadastro por departamento
- Histórico de contratos
- Gestão de salários

---

## 15. MÓDULO DE SALÁRIOS

### Cálculo Automático
- Salário Base
- Subsídios (Alimentação, Transporte, etc.)
- Horas Extras
- INSS (Desconto)
- IRT (Desconto)
- Outros descontos
- **Salário Líquido** (cálculo automático)

### Documentos
- Recibo salarial em PDF
- Folha de pagamento
- Resumo mensal
- Resumo anual

### Funcionalidades
- Cálculo automático de descontos
- Geração de recibos
- Exportação de folha de pagamento
- Histórico de salários

---

## 16. MÓDULO DE FREQUÊNCIA

### Registos
- Presenças
- Faltas
- Justificações

### Dados
- Data
- Aluno
- Turma
- Professor
- Situação
- Justificativa

### Relatórios
- Percentagem de frequência por aluno
- Percentagem de frequência por turma
- Mapa de faltas
- Relatório de justificações

---

## 17. MÓDULO DE AVALIAÇÕES

### Tipos de Avaliação
- Testes
- Provas
- Exames
- Trabalhos práticos

### Dados
- Disciplina
- Aluno
- Turma
- Tipo de avaliação
- Nota
- Data

### Funcionalidades
- Cálculo automático de média
- Classificação
- Ranking de alunos
- Estatísticas académicas

---

## 18. MÓDULO DE BOLETINS

### Conteúdo
- Dados do aluno
- Turma
- Período
- Disciplinas
- Notas
- Média
- Observações
- Assinatura do professor
- Carimbo da escola

### Funcionalidades
- Geração automática
- Exportação em PDF
- Impressão
- Envio por email

---

## 19. MÓDULO DE PAUTAS

### Conteúdo
- Lista de alunos
- Disciplinas
- Notas
- Médias
- Classificações
- Ranking

### Tipos
- Pauta de frequência
- Pauta de avaliação
- Pauta final
- Acta final

### Funcionalidades
- Geração automática
- Exportação em PDF
- Impressão

---

## 20. MÓDULO DE BIBLIOTECA

### Itens
- Livros
- Revistas
- Materiais audiovisuais

### Dados do Livro
- Título
- Autor
- ISBN
- Editora
- Ano de publicação
- Número de cópias
- Localização

### Empréstimos e Devoluções
- Data de empréstimo
- Data de devolução
- Multa por atraso
- Histórico de empréstimos

---

## 21. MÓDULO DE INVENTÁRIO

### Categorias
- Equipamentos (Computadores, Projectores, Impressoras, etc.)
- Mobiliário (Mesas, Carteiras, Estantes, etc.)
- Materiais (Papelaria, Consumíveis, etc.)

### Dados
- Descrição
- Quantidade
- Data de aquisição
- Valor
- Localização
- Responsável
- Estado

---

## 22. MÓDULO DE PATRIMÓNIO

### Registos
- Código de bem
- Descrição
- Data de aquisição
- Valor de aquisição
- Taxa de depreciação
- Valor actual
- Localização
- Responsável
- Estado

### Funcionalidades
- Cadastro de bens
- Cálculo automático de depreciação
- Relatório de depreciação
- Transferência de bens

---

## 23. DASHBOARD EXECUTIVO

### Gráficos e Estatísticas
- Total de alunos (gráfico de evolução)
- Novas matrículas (mês/ano)
- Receita diária
- Receita mensal
- Receita anual
- Dívidas totais
- Saldo de caixa
- Lucro estimado
- Salários a pagar
- Número de professores
- Número de funcionários
- Número de turmas
- Taxa de frequência média
- Resultados académicos (gráfico)
- Top 10 devedores
- Top 10 pagadores
- Receita por turma (gráfico)
- Receita por classe (gráfico)
- Receita por mês (gráfico)
- Receita comparativa (ano anterior vs actual)

### Atualização
- Dados em tempo real
- Gráficos dinâmicos
- Filtros por período

---

## 24. PESQUISA GLOBAL

### Funcionalidades
- Barra de pesquisa inteligente
- Pesquisa em toda a base de dados
- Resultados instantâneos
- Filtros avançados
- Histórico de pesquisas

---

## 25. MÓDULO DE RELATÓRIOS

### Períodos
- Diário
- Semanal
- Mensal
- Trimestral
- Semestral
- Anual

### Tipos de Relatório
- **Financeiros**: Receitas, Despesas, Saldos, Devedores
- **Académicos**: Avaliações, Frequência, Boletins, Pautas
- **Administrativos**: Alunos, Professores, Funcionários, Turmas

### Exportação
- PDF
- Excel
- Impressão
- Email

---

## 26. AUTOMAÇÕES

### Ao Realizar Pagamento
- ✅ Actualizar Caixa
- ✅ Actualizar Dashboard
- ✅ Actualizar Relatórios
- ✅ Gerar Recibo
- ✅ Gerar Factura
- ✅ Actualizar Histórico
- ✅ Actualizar Saldo do Aluno

### Ao Realizar Matrícula
- ✅ Actualizar Turmas
- ✅ Actualizar Propinas
- ✅ Actualizar Frequência
- ✅ Actualizar Estatísticas
- ✅ Gerar Número de Matrícula
- ✅ Gerar Número de Processo
- ✅ Criar Ficha do Aluno
- ✅ Gerar Recibo de Matrícula

### Ao Registar Avaliação
- ✅ Calcular Média
- ✅ Actualizar Dashboard
- ✅ Gerar Relatório
- ✅ Notificar Encarregado (opcional)

### Ao Registar Frequência
- ✅ Calcular Percentagem
- ✅ Actualizar Relatório
- ✅ Verificar Faltas

---

## 27. MÓDULO DE CONFIGURAÇÕES

### Definições da Escola
- Nome da escola
- Logótipo
- Morada
- Telefone
- Email
- Website
- NIF
- Registo comercial

### Configurações de Período
- Datas de início/fim
- Períodos escolares
- Férias

### Valores
- Valor da matrícula
- Valor de propina
- Multa por atraso
- Outros valores

### Utilizadores
- Gestão de utilizadores
- Perfis e permissões
- Alteração de senha

---

## 28. MÓDULO DE BACKUP

### Funcionalidades
- Backup automático diário
- Backup manual
- Restauro de dados
- Histórico de backups
- Protecção contra eliminação acidental

### Auditoria
- Registo de todas as alterações
- Utilizador que fez a alteração
- Data e hora
- Tipo de operação
- Dados alterados

---

## 29. OTIMIZAÇÃO TÉCNICA

### Limpeza
- ✅ Eliminar folhas duplicadas
- ✅ Eliminar fórmulas repetidas
- ✅ Eliminar erros VBA
- ✅ Eliminar ligações quebradas
- ✅ Optimizar velocidade de cálculo

### Estrutura de Código
- Código organizado em módulos
- Classes bem definidas
- Funções reutilizáveis
- Comentários explicativos
- Tratamento de erros

### Compatibilidade
- ✅ Excel 2019
- ✅ Excel 2021
- ✅ Microsoft 365

---

## 30. ENTREGA FINAL

### Ficheiro
- **Nome**: Luvavuki_School_ERP.xlsm
- **Formato**: Excel com macros
- **Tamanho**: Otimizado para performance
- **Status**: Pronto para utilização imediata

### Funcionalidades
- ✅ Totalmente funcional
- ✅ Profissional e moderno
- ✅ Rápido e responsivo
- ✅ Seguro com autenticação
- ✅ Automatizado
- ✅ Sem necessidade de configurações adicionais
- ✅ Pronto para implementação em escolas de Angola

---

## CONCLUSÃO

O Luvavuki School ERP 2026 é um sistema completo, integrado e automatizado que oferece uma solução profissional para a gestão escolar em Angola, comparável aos sistemas Primavera, PHC ou Sage, mas totalmente adaptado às necessidades locais.

**Versão**: 2026.1
**Status**: Em Desenvolvimento
**Data de Versão**: Julho 2026
