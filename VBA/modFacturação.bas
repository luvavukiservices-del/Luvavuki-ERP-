' =============================================================================
' MÓDULO: modFacturação
' DESCRIÇÃO: Gestão de facturação, recibos e documentos financeiros
' VERSÃO: 2026.1
' DATA: 17/07/2026
' =============================================================================

Option Explicit

' =============================================================================
' FUNÇÃO: CriarFactura
' DESCRIÇÃO: Cria nova factura
' PARÂMETROS: IDAluno As Long, descrição As String, valor As Currency, _
'             iva As Currency
' RETORNA: Long (ID da factura criada)
' =============================================================================
Public Function CriarFactura(IDAluno As Long, descrição As String, _
                             valor As Currency, iva As Currency) As Long
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim nFactura As String
    Dim IDFactura As Long
    Dim total As Currency
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    
    ' Validar dados
    If valor <= 0 Then
        MsgBox "Valor deve ser maior que zero!", vbExclamation
        CriarFactura = 0
        Exit Function
    End If
    
    If Trim(descrição) = "" Then
        MsgBox "Descrição é obrigatória!", vbExclamation
        CriarFactura = 0
        Exit Function
    End If
    
    ' Encontrar última linha
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    IDFactura = ultimaLinha - 1
    
    ' Gerar número de factura
    nFactura = GerarNúmeroFactura()
    
    ' Calcular total
    total = valor + iva
    
    ' Inserir factura
    With ws
        .Cells(ultimaLinha, 1).Value = IDFactura
        .Cells(ultimaLinha, 2).Value = nFactura
        .Cells(ultimaLinha, 3).Value = "Factura"
        .Cells(ultimaLinha, 4).Value = Date
        .Cells(ultimaLinha, 5).Value = IDAluno
        .Cells(ultimaLinha, 6).Value = descrição
        .Cells(ultimaLinha, 7).Value = valor
        .Cells(ultimaLinha, 8).Value = iva
        .Cells(ultimaLinha, 9).Value = total
        .Cells(ultimaLinha, 10).Value = ""
        .Cells(ultimaLinha, 11).Value = ""
        .Cells(ultimaLinha, 12).Value = ""
        .Cells(ultimaLinha, 13).Value = "Emitida"
        .Cells(ultimaLinha, 14).Value = Now()
        .Cells(ultimaLinha, 15).Value = gUsuarioActual
    End With
    
    ' Registar operação
    Call RegistarOperação(gUsuarioActual, "FACTURA", "tblFacturas", IDFactura, _
                         "Factura criada: " & nFactura)
    
    MsgBox "Factura criada com sucesso!" & vbNewLine & _
           "Número: " & nFactura & vbNewLine & _
           "Valor: " & FormataValorMoneda(total), vbInformation
    
    CriarFactura = IDFactura
    Exit Function
Erro:
    MsgBox "Erro ao criar factura: " & Err.Description, vbCritical
    CriarFactura = 0
End Function

' =============================================================================
' FUNÇÃO: GerarNúmeroFactura
' DESCRIÇÃO: Gera número único de factura
' RETORNA: String
' =============================================================================
Private Function GerarNúmeroFactura() As String
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim nFactura As String
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    nFactura = "FT" & Format(Year(Date), "0000") & Format(Month(Date), "00") & _
               Format(ultimaLinha, "00000")
    
    GerarNúmeroFactura = nFactura
End Function

' =============================================================================
' FUNÇÃO: CriarFacturaRecibo
' DESCRIÇÃO: Cria factura-recibo (documento simplificado)
' PARÂMETROS: IDAluno As Long, descrição As String, valor As Currency
' RETORNA: Long
' =============================================================================
Public Function CriarFacturaRecibo(IDAluno As Long, descrição As String, _
                                   valor As Currency) As Long
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim nFactura As String
    Dim IDFactura As Long
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    IDFactura = ultimaLinha - 1
    nFactura = GerarNúmeroFactura()
    
    With ws
        .Cells(ultimaLinha, 1).Value = IDFactura
        .Cells(ultimaLinha, 2).Value = nFactura
        .Cells(ultimaLinha, 3).Value = "Factura-Recibo"
        .Cells(ultimaLinha, 4).Value = Date
        .Cells(ultimaLinha, 5).Value = IDAluno
        .Cells(ultimaLinha, 6).Value = descrição
        .Cells(ultimaLinha, 7).Value = valor
        .Cells(ultimaLinha, 8).Value = 0
        .Cells(ultimaLinha, 9).Value = valor
        .Cells(ultimaLinha, 13).Value = "Emitida"
        .Cells(ultimaLinha, 14).Value = Now()
        .Cells(ultimaLinha, 15).Value = gUsuarioActual
    End With
    
    Call RegistarOperação(gUsuarioActual, "FACTURA", "tblFacturas", IDFactura, _
                         "Factura-Recibo criada: " & nFactura)
    
    CriarFacturaRecibo = IDFactura
    Exit Function
Erro:
    MsgBox "Erro ao criar factura-recibo: " & Err.Description, vbCritical
    CriarFacturaRecibo = 0
End Function

' =============================================================================
' FUNÇÃO: CriarRecibo
' DESCRIÇÃO: Cria recibo de pagamento
' PARÂMETROS: IDPagamento As Long, IDAluno As Long, valor As Currency, _
'             método As String
' RETORNA: Long
' =============================================================================
Public Function CriarRecibo(IDPagamento As Long, IDAluno As Long, _
                            valor As Currency, método As String) As Long
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim nRecibo As String
    Dim IDRecibo As Long
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblRecibos")
    
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    IDRecibo = ultimaLinha - 1
    nRecibo = GerarNúmeroRecibo()
    
    With ws
        .Cells(ultimaLinha, 1).Value = IDRecibo
        .Cells(ultimaLinha, 2).Value = nRecibo
        .Cells(ultimaLinha, 3).Value = Date
        .Cells(ultimaLinha, 4).Value = IDAluno
        .Cells(ultimaLinha, 5).Value = valor
        .Cells(ultimaLinha, 6).Value = método
        .Cells(ultimaLinha, 7).Value = IDPagamento
        .Cells(ultimaLinha, 8).Value = "Gerado"
        .Cells(ultimaLinha, 9).Value = Now()
        .Cells(ultimaLinha, 10).Value = gUsuarioActual
    End With
    
    Call RegistarOperação(gUsuarioActual, "RECIBO", "tblRecibos", IDRecibo, _
                         "Recibo criado: " & nRecibo)
    
    CriarRecibo = IDRecibo
    Exit Function
Erro:
    MsgBox "Erro ao criar recibo: " & Err.Description, vbCritical
    CriarRecibo = 0
End Function

' =============================================================================
' FUNÇÃO: GerarNúmeroRecibo
' DESCRIÇÃO: Gera número único de recibo
' RETORNA: String
' =============================================================================
Private Function GerarNúmeroRecibo() As String
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim nRecibo As String
    
    Set ws = ThisWorkbook.Sheets("tblRecibos")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    nRecibo = "RC" & Format(Year(Date), "0000") & Format(Month(Date), "00") & _
              Format(ultimaLinha, "00000")
    
    GerarNúmeroRecibo = nRecibo
End Function

' =============================================================================
' SUB: MarcarFacturaComoPaga
' DESCRIÇÃO: Marca factura como paga
' PARÂMETROS: IDFactura As Long, método As String, referência As String
' =============================================================================
Public Sub MarcarFacturaComoPaga(IDFactura As Long, método As String, _
                                 referência As String)
    Dim ws As Worksheet
    Dim rng As Range
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    Set rng = ws.Range("A:A").Find(IDFactura, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Factura não encontrada!", vbCritical
        Exit Sub
    End If
    
    rng.Offset(0, 12).Value = "Paga"
    rng.Offset(0, 9).Value = Date
    rng.Offset(0, 10).Value = método
    rng.Offset(0, 11).Value = referência
    rng.Offset(0, 14).Value = Now()
    
    Call RegistarOperação(gUsuarioActual, "FACTURA_PAGA", "tblFacturas", IDFactura, _
                         "Factura marcada como paga")
    
    MsgBox "Factura marcada como paga!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao marcar factura como paga: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: CancelarFactura
' DESCRIÇÃO: Cancela factura
' PARÂMETROS: IDFactura As Long, motivo As String
' =============================================================================
Public Sub CancelarFactura(IDFactura As Long, motivo As String)
    Dim ws As Worksheet
    Dim rng As Range
    Dim resposta As VbMsgBoxResult
    
    On Error GoTo Erro
    
    resposta = MsgBox("Tem certeza que deseja cancelar esta factura?" & vbNewLine & _
                     "Esta operação não pode ser revertida!", vbYesNo + vbQuestion)
    
    If resposta = vbNo Then Exit Sub
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    Set rng = ws.Range("A:A").Find(IDFactura, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Factura não encontrada!", vbCritical
        Exit Sub
    End If
    
    rng.Offset(0, 12).Value = "Cancelada"
    rng.Offset(0, 14).Value = Now()
    
    Call RegistarOperação(gUsuarioActual, "FACTURA_CANCELADA", "tblFacturas", IDFactura, _
                         "Motivo: " & motivo)
    
    MsgBox "Factura cancelada com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao cancelar factura: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: ExportarFacturaParaPDF
' DESCRIÇÃO: Exporta factura para PDF
' PARÂMETROS: IDFactura As Long
' =============================================================================
Public Sub ExportarFacturaParaPDF(IDFactura As Long)
    Dim ws As Worksheet
    Dim rng As Range
    Dim caminhoPDF As String
    Dim nFactura As String
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    Set rng = ws.Range("A:A").Find(IDFactura, LookIn:=xlValues)
    
    If rng Is Nothing Then
        MsgBox "Factura não encontrada!", vbCritical
        Exit Sub
    End If
    
    nFactura = rng.Offset(0, 1).Value
    caminhoPDF = ThisWorkbook.Path & "\Facturas\" & nFactura & ".pdf"
    
    ' Criar pasta se não existir
    If Dir(ThisWorkbook.Path & "\Facturas\", vbDirectory) = "" Then
        MkDir ThisWorkbook.Path & "\Facturas\"
    End If
    
    ' Exportar para PDF (requer Excel 2007+)
    rng.Range.ExportAsFixedFormat Type:=xlTypePDF, Filename:=caminhoPDF, _
                                  Quality:=xlQualityStandard, IncludeDocProperties:=True
    
    rng.Offset(0, 11).Value = True ' Marcar como exportada
    
    Call RegistarOperação(gUsuarioActual, "FACTURA_PDF", "tblFacturas", IDFactura, _
                         "Factura exportada para PDF")
    
    MsgBox "Factura exportada para: " & caminhoPDF, vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao exportar factura para PDF: " & Err.Description, vbCritical
End Sub

' =============================================================================
' SUB: GerarRelatorioFacturas
' DESCRIÇÃO: Gera relatório de facturas num período
' PARÂMETROS: dataInício As Date, dataFim As Date
' =============================================================================
Public Sub GerarRelatorioFacturas(dataInício As Date, dataFim As Date)
    Dim ws As Worksheet
    Dim wsRel As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    Dim linha As Long
    Dim totalEmitidas As Currency
    Dim totalPagas As Currency
    Dim totalCanceladas As Currency
    
    On Error GoTo Erro
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    
    ' Criar ou limpar folha
    On Error Resume Next
    Set wsRel = ThisWorkbook.Sheets("RelatorioFacturas")
    If wsRel Is Nothing Then
        Set wsRel = ThisWorkbook.Sheets.Add
        wsRel.Name = "RelatorioFacturas"
    Else
        wsRel.Cells.Clear
    End If
    On Error GoTo Erro
    
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' Cabeçalhos
    With wsRel
        .Cells(1, 1).Value = "RELATÓRIO DE FACTURAS"
        .Cells(1, 1).Font.Bold = True
        .Cells(1, 1).Font.Size = 14
        
        .Cells(2, 1).Value = "Período: " & FormataData(dataInício) & " a " & FormataData(dataFim)
        
        .Cells(4, 1).Value = "Número Factura"
        .Cells(4, 2).Value = "Data"
        .Cells(4, 3).Value = "Tipo"
        .Cells(4, 4).Value = "Valor"
        .Cells(4, 5).Value = "IVA"
        .Cells(4, 6).Value = "Total"
        .Cells(4, 7).Value = "Estado"
        
        .Range("A4:G4").Font.Bold = True
        .Range("A4:G4").Interior.Color = RGB(0, 102, 204)
        .Range("A4:G4").Font.Color = RGB(255, 255, 255)
    End With
    
    linha = 5
    totalEmitidas = 0
    totalPagas = 0
    totalCanceladas = 0
    
    ' Preenchimento de dados
    For i = 2 To ultimaLinha
        If ws.Cells(i, 4).Value >= dataInício And ws.Cells(i, 4).Value <= dataFim Then
            With wsRel
                .Cells(linha, 1).Value = ws.Cells(i, 2).Value
                .Cells(linha, 2).Value = ws.Cells(i, 4).Value
                .Cells(linha, 3).Value = ws.Cells(i, 3).Value
                .Cells(linha, 4).Value = ws.Cells(i, 7).Value
                .Cells(linha, 5).Value = ws.Cells(i, 8).Value
                .Cells(linha, 6).Value = ws.Cells(i, 9).Value
                .Cells(linha, 7).Value = ws.Cells(i, 13).Value
            End With
            
            ' Acumular totais
            Select Case ws.Cells(i, 13).Value
                Case "Emitida"
                    totalEmitidas = totalEmitidas + ws.Cells(i, 9).Value
                Case "Paga"
                    totalPagas = totalPagas + ws.Cells(i, 9).Value
                Case "Cancelada"
                    totalCanceladas = totalCanceladas + ws.Cells(i, 9).Value
            End Select
            
            linha = linha + 1
        End If
    Next i
    
    ' Totais
    With wsRel
        .Cells(linha + 1, 5).Value = "TOTAL EMITIDAS:"
        .Cells(linha + 1, 6).Value = totalEmitidas
        
        .Cells(linha + 2, 5).Value = "TOTAL PAGAS:"
        .Cells(linha + 2, 6).Value = totalPagas
        
        .Cells(linha + 3, 5).Value = "TOTAL CANCELADAS:"
        .Cells(linha + 3, 6).Value = totalCanceladas
    End With
    
    ' Formatar como moeda
    wsRel.Range("D:F").NumberFormat = "#,##0.00 Kz"
    wsRel.Columns.AutoFit
    
    MsgBox "Relatório de facturas gerado com sucesso!", vbInformation
    
    Exit Sub
Erro:
    MsgBox "Erro ao gerar relatório: " & Err.Description, vbCritical
End Sub

' =============================================================================
' FUNÇÃO: ListarFacturasPorAluno
' DESCRIÇÃO: Lista todas as facturas de um aluno
' PARÂMETROS: IDAluno As Long
' RETORNA: Collection
' =============================================================================
Public Function ListarFacturasPorAluno(IDAluno As Long) As Collection
    Dim ws As Worksheet
    Dim col As New Collection
    Dim ultimaLinha As Long
    Dim i As Long
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For i = 2 To ultimaLinha
        If ws.Cells(i, 5).Value = IDAluno Then
            col.Add ws.Cells(i, 1).Value
        End If
    Next i
    
    Set ListarFacturasPorAluno = col
End Function

' =============================================================================
' FUNÇÃO: CalcularTotalFacturasEmAberto
' DESCRIÇÃO: Calcula total de facturas em aberto para um aluno
' PARÂMETROS: IDAluno As Long
' RETORNA: Currency
' =============================================================================
Public Function CalcularTotalFacturasEmAberto(IDAluno As Long) As Currency
    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim i As Long
    Dim total As Currency
    
    Set ws = ThisWorkbook.Sheets("tblFacturas")
    ultimaLinha = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    total = 0
    
    For i = 2 To ultimaLinha
        If ws.Cells(i, 5).Value = IDAluno And ws.Cells(i, 13).Value = "Emitida" Then
            total = total + ws.Cells(i, 9).Value
        End If
    Next i
    
    CalcularTotalFacturasEmAberto = total
End Function
