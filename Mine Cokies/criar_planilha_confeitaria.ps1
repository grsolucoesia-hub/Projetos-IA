# Planilha de Controle Financeiro e Estoque - Confeitaria
$ErrorActionPreference = "Stop"
$outputPath = Join-Path $PSScriptRoot "Controle_Confeitaria.xlsx"

if (Test-Path $outputPath) { Remove-Item $outputPath -Force }

function RGB([int]$r, [int]$g, [int]$b) { return $r + ($g * 256) + ($b * 65536) }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$excel.ScreenUpdating = $false

try {
    $wb = $excel.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 6) { [void]$wb.Worksheets.Add() }
    while ($wb.Worksheets.Count -gt 6) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }

    $wsDash     = $wb.Worksheets.Item(1)
    $wsEntradas = $wb.Worksheets.Item(2)
    $wsSaidas   = $wb.Worksheets.Item(3)
    $wsEstoque  = $wb.Worksheets.Item(4)
    $wsFluxo    = $wb.Worksheets.Item(5)
    $wsCat      = $wb.Worksheets.Item(6)

    $wsDash.Name     = "Dashboard"
    $wsEntradas.Name = "Entradas"
    $wsSaidas.Name   = "Saidas"
    $wsEstoque.Name  = "Estoque"
    $wsFluxo.Name    = "Fluxo_Mensal"
    $wsCat.Name      = "Categorias"

    # Identidade MinÃª Cookies (logo Instagram: vinho #8F1428 + rosa claro)
    $cHeader = RGB 143 20 40      # vinho marca
    $cAccent = RGB 196 80 100     # rosa-vinho medio
    $cLight  = RGB 252 232 235    # rosa bem claro (linhas zebradas)
    $cPink   = RGB 247 208 214    # rosa logo
    $cCream  = RGB 255 245 242    # fundo creme
    $cGreen  = RGB 70 120 80      # entradas
    $cRed    = RGB 143 20 40      # saidas = vinho marca
    $cBlue   = RGB 110 50 70      # estoque (vinho suave)
    $cYellow = RGB 255 236 220    # destaques
    $cWhite  = RGB 255 255 255
    $cBrown  = RGB 74 21 32       # texto escuro

    $logoPath   = Join-Path $PSScriptRoot "assets_minecookie\minecookie_logo_brand.png"
    $bannerPath = Join-Path $PSScriptRoot "assets_minecookie\minecookie_header_banner.png"
    $cookiePath = Join-Path $PSScriptRoot "assets_minecookie\minecookie_banner.png"
    $marca = "Min" + [char]0x00EA + " Cookies"

    # ========== CATEGORIAS ==========
    $wsCat.Tab.Color = $cAccent
    $wsCat.Cells.Item(1, 1).Value2 = "$marca  |  CATEGORIAS E LISTAS DE APOIO"
    [void]$wsCat.Range("A1:F1").Merge()
    $wsCat.Range("A1").Font.Bold = $true
    $wsCat.Range("A1").Font.Size = 14
    $wsCat.Range("A1").Font.Name = "Georgia"
    $wsCat.Range("A1").Font.Color = $cPink
    $wsCat.Range("A1:F1").Interior.Color = $cHeader
    $wsCat.Range("A1:F50").Interior.Color = $cCream
    $wsCat.Range("A1:F1").Interior.Color = $cHeader

    $wsCat.Cells.Item(3, 1).Value2 = "Fontes de Receita"
    $wsCat.Cells.Item(3, 1).Font.Bold = $true
    $wsCat.Cells.Item(3, 1).Interior.Color = $cAccent
    $wsCat.Cells.Item(3, 1).Font.Color = $cWhite

    $fontesReceita = @(
        "Delivery (iFood)",
        "Delivery (Rappi)",
        "Delivery Proprio",
        "Feiras e Eventos",
        "Encomendas",
        "Venda Avulsa / Balcao",
        "Revenda / Parcerias",
        "Assinaturas / Cestas",
        "Workshops / Cursos",
        "Outros"
    )
    for ($i = 0; $i -lt $fontesReceita.Count; $i++) {
        $wsCat.Cells.Item(4 + $i, 1).Value2 = $fontesReceita[$i]
    }

    $wsCat.Cells.Item(3, 2).Value2 = "Tipo (Custo ou Despesa)"
    $wsCat.Cells.Item(3, 2).Font.Bold = $true
    $wsCat.Cells.Item(3, 2).Interior.Color = $cAccent
    $wsCat.Cells.Item(3, 2).Font.Color = $cWhite
    $tipos = @("Custo Variavel", "Despesa Fixa", "Investimento", "Despesa Variavel")
    for ($i = 0; $i -lt $tipos.Count; $i++) {
        $wsCat.Cells.Item(4 + $i, 2).Value2 = $tipos[$i]
    }

    $wsCat.Cells.Item(3, 3).Value2 = "Categoria de Saida"
    $wsCat.Cells.Item(3, 3).Font.Bold = $true
    $wsCat.Cells.Item(3, 3).Interior.Color = $cAccent
    $wsCat.Cells.Item(3, 3).Font.Color = $cWhite

    $catsSaida = @(
        "Estoque Alimenticio",
        "Embalagens",
        "Decoracao e Acabamento",
        "Gas de Cozinha",
        "Conta de Agua",
        "Conta de Luz",
        "Aluguel",
        "Internet / Telefone",
        "Marketing e Publicidade",
        "Equipamentos",
        "Manutencao de Equipamentos",
        "Salarios e Pro-labore",
        "INSS / Impostos",
        "Taxas de Delivery (iFood/Rappi)",
        "Transporte / Combustivel",
        "Limpeza e Higiene",
        "Uniformes e EPI",
        "Software / Sistemas",
        "Embalagens Termicas / Isopor",
        "Utensilios de Cozinha",
        "Seguro",
        "Contabilidade",
        "Capacitacao / Cursos",
        "Outros"
    )
    for ($i = 0; $i -lt $catsSaida.Count; $i++) {
        $wsCat.Cells.Item(4 + $i, 3).Value2 = $catsSaida[$i]
    }

    $wsCat.Cells.Item(3, 4).Value2 = "Forma de Pagamento"
    $wsCat.Cells.Item(3, 4).Font.Bold = $true
    $wsCat.Cells.Item(3, 4).Interior.Color = $cAccent
    $wsCat.Cells.Item(3, 4).Font.Color = $cWhite
    $pagamentos = @("Dinheiro", "PIX", "Debito", "Credito", "Transferencia", "Boleto", "iFood (repasse)", "Outro")
    for ($i = 0; $i -lt $pagamentos.Count; $i++) {
        $wsCat.Cells.Item(4 + $i, 4).Value2 = $pagamentos[$i]
    }

    $wsCat.Cells.Item(3, 5).Value2 = "Unidade de Medida"
    $wsCat.Cells.Item(3, 5).Font.Bold = $true
    $wsCat.Cells.Item(3, 5).Interior.Color = $cAccent
    $wsCat.Cells.Item(3, 5).Font.Color = $cWhite
    $unidades = @("kg", "g", "L", "ml", "un", "cx", "pct", "dz")
    for ($i = 0; $i -lt $unidades.Count; $i++) {
        $wsCat.Cells.Item(4 + $i, 5).Value2 = $unidades[$i]
    }

    $wsCat.Cells.Item(3, 6).Value2 = "Categoria de Estoque"
    $wsCat.Cells.Item(3, 6).Font.Bold = $true
    $wsCat.Cells.Item(3, 6).Interior.Color = $cAccent
    $wsCat.Cells.Item(3, 6).Font.Color = $cWhite
    $catsEstoque = @(
        "Farinhas e Amidos",
        "Acucares e Adocantes",
        "Laticinios",
        "Ovos",
        "Chocolates e Cacau",
        "Frutas Frescas",
        "Frutas Secas / Oleaginosas",
        "Essencias e Aromas",
        "Corantes",
        "Cremes e Recheios",
        "Embalagens",
        "Formas e Moldes",
        "Decoracao (sprinkles, flores)",
        "Conservantes / Aditivos",
        "Bebidas",
        "Limpeza",
        "Outros"
    )
    for ($i = 0; $i -lt $catsEstoque.Count; $i++) {
        $wsCat.Cells.Item(4 + $i, 6).Value2 = $catsEstoque[$i]
    }

    $wsCat.Columns.Item(1).ColumnWidth = 26
    $wsCat.Columns.Item(2).ColumnWidth = 20
    $wsCat.Columns.Item(3).ColumnWidth = 30
    $wsCat.Columns.Item(4).ColumnWidth = 18
    $wsCat.Columns.Item(5).ColumnWidth = 16
    $wsCat.Columns.Item(6).ColumnWidth = 28

    $wsCat.Cells.Item(30, 1).Value2 = "INSTRUCOES:"
    $wsCat.Cells.Item(30, 1).Font.Bold = $true
    $wsCat.Cells.Item(31, 1).Value2 = "1. Nao apague os itens das listas - as abas Entradas, Saidas e Estoque usam estas listas nos menus suspensos."
    $wsCat.Cells.Item(32, 1).Value2 = "2. Voce pode ADICIONAR novos itens abaixo das listas existentes (nas colunas A a F)."
    $wsCat.Cells.Item(33, 1).Value2 = "3. Preencha Entradas e Saidas diariamente. O Dashboard atualiza automaticamente."

    # ========== ENTRADAS ==========
    $wsEntradas.Tab.Color = $cGreen
    $wsEntradas.Cells.Item(1, 1).Value2 = "$marca  |  REGISTRO DE ENTRADAS (RECEITAS)"
    [void]$wsEntradas.Range("A1:J1").Merge()
    $wsEntradas.Range("A1").Font.Bold = $true
    $wsEntradas.Range("A1").Font.Size = 14
    $wsEntradas.Range("A1").Font.Name = "Georgia"
    $wsEntradas.Range("A1").Font.Color = $cPink
    $wsEntradas.Range("A1:J1").Interior.Color = $cHeader
    $wsEntradas.Range("A1:J1").RowHeight = 32
    $wsEntradas.Range("A1").HorizontalAlignment = -4108
    $wsEntradas.Tab.Color = $cGreen

    $headersEnt = @("Data", "Descricao / Produto", "Fonte de Receita", "Cliente / Canal", "Qtd", "Valor Unitario (R$)", "Valor Total (R$)", "Forma de Pagamento", "Mes Ref.", "Observacoes")
    for ($c = 0; $c -lt $headersEnt.Count; $c++) {
        $cell = $wsEntradas.Cells.Item(3, $c + 1)
        $cell.Value2 = $headersEnt[$c]
        $cell.Font.Bold = $true
        $cell.Font.Color = $cPink
        $cell.Interior.Color = $cHeader
        $cell.HorizontalAlignment = -4108
    }

    for ($r = 4; $r -le 53; $r++) {
        $wsEntradas.Cells.Item($r, 7).FormulaLocal = '=SE(OU(E' + $r + '="";F' + $r + '="");"";E' + $r + '*F' + $r + ')'
        $wsEntradas.Cells.Item($r, 9).FormulaLocal = '=SE(A' + $r + '="";"";TEXTO(A' + $r + ';"mm/aaaa"))'
        if ($r % 2 -eq 0) { $wsEntradas.Range("A$r`:J$r").Interior.Color = $cLight }
    }

    $exemplosEnt = @(
        @("2026-07-01", "Bolo de chocolate 1kg", "Encomendas", "Maria Silva", 1, 120, "PIX", "Pedido aniversario"),
        @("2026-07-02", "Brigadeiro gourmet cx 12", "Delivery (iFood)", "Pedido #4521", 3, 28, "iFood (repasse)", ""),
        @("2026-07-03", "Docinhos sortidos 50un", "Feiras e Eventos", "Feira Parque Central", 2, 80, "Dinheiro", ""),
        @("2026-07-04", "Cupcake avulso", "Venda Avulsa / Balcao", "Cliente balcao", 5, 12, "PIX", ""),
        @("2026-07-05", "Torta de limao", "Encomendas", "Joao Pedro", 1, 95, "Credito", "")
    )
    for ($i = 0; $i -lt $exemplosEnt.Count; $i++) {
        $r = 4 + $i
        $ex = $exemplosEnt[$i]
        $wsEntradas.Cells.Item($r, 1).NumberFormat = "dd/mm/yyyy"
        $wsEntradas.Cells.Item($r, 1).Formula = [datetime]::ParseExact($ex[0], "yyyy-MM-dd", $null).ToString("yyyy-MM-dd")
        $wsEntradas.Cells.Item($r, 2).Value2 = [string]$ex[1]
        $wsEntradas.Cells.Item($r, 3).Value2 = [string]$ex[2]
        $wsEntradas.Cells.Item($r, 4).Value2 = [string]$ex[3]
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $wsEntradas.Cells.Item($r, 5).Value2 = ([double]$ex[4]).ToString($inv)
        $wsEntradas.Cells.Item($r, 6).Value2 = ([double]$ex[5]).ToString($inv)
        $wsEntradas.Cells.Item($r, 8).Value2 = [string]$ex[6]
        $wsEntradas.Cells.Item($r, 10).Value2 = [string]$ex[7]
    }

    $wsEntradas.Range("A4:A53").NumberFormat = "dd/mm/yyyy"
    $wsEntradas.Range("F4:F53").NumberFormat = "#,##0.00"
    $wsEntradas.Range("G4:G53").NumberFormat = '"R$"#,##0.00'

    $dv = $wsEntradas.Range("C4:C53").Validation
    $dv.Delete()
    [void]$dv.Add(3, 1, 1, "=Categorias!`$A`$4:`$A`$13")
    $dv.IgnoreBlank = $true
    $dv.InCellDropdown = $true

    $dv = $wsEntradas.Range("H4:H53").Validation
    $dv.Delete()
    [void]$dv.Add(3, 1, 1, "=Categorias!`$D`$4:`$D`$11")
    $dv.IgnoreBlank = $true
    $dv.InCellDropdown = $true

    $wsEntradas.Cells.Item(55, 6).Value2 = "TOTAL ENTRADAS:"
    $wsEntradas.Cells.Item(55, 6).Font.Bold = $true
    $wsEntradas.Cells.Item(55, 7).Formula = "=SUM(G4:G53)"
    $wsEntradas.Cells.Item(55, 7).Font.Bold = $true
    $wsEntradas.Cells.Item(55, 7).NumberFormat = '"R$"#,##0.00'
    $wsEntradas.Cells.Item(55, 7).Interior.Color = $cYellow

    $wsEntradas.Columns.Item(1).ColumnWidth = 12
    $wsEntradas.Columns.Item(2).ColumnWidth = 28
    $wsEntradas.Columns.Item(3).ColumnWidth = 22
    $wsEntradas.Columns.Item(4).ColumnWidth = 22
    $wsEntradas.Columns.Item(5).ColumnWidth = 8
    $wsEntradas.Columns.Item(6).ColumnWidth = 18
    $wsEntradas.Columns.Item(7).ColumnWidth = 16
    $wsEntradas.Columns.Item(8).ColumnWidth = 16
    $wsEntradas.Columns.Item(9).ColumnWidth = 10
    $wsEntradas.Columns.Item(10).ColumnWidth = 22
    [void]$wsEntradas.Range("A3:J3").AutoFilter()

    # ========== SAIDAS ==========
    $wsSaidas.Tab.Color = $cRed
    $wsSaidas.Cells.Item(1, 1).Value2 = "$marca  |  REGISTRO DE SAIDAS (CUSTOS E DESPESAS)"
    [void]$wsSaidas.Range("A1:K1").Merge()
    $wsSaidas.Range("A1").Font.Bold = $true
    $wsSaidas.Range("A1").Font.Size = 14
    $wsSaidas.Range("A1").Font.Name = "Georgia"
    $wsSaidas.Range("A1").Font.Color = $cPink
    $wsSaidas.Range("A1:K1").Interior.Color = $cHeader
    $wsSaidas.Range("A1:K1").RowHeight = 32
    $wsSaidas.Range("A1").HorizontalAlignment = -4108
    $wsSaidas.Tab.Color = $cHeader

    $headersSai = @("Data", "Descricao", "Tipo", "Categoria", "Fornecedor", "Qtd", "Valor Unitario (R$)", "Valor Total (R$)", "Forma de Pagamento", "Mes Ref.", "Observacoes")
    for ($c = 0; $c -lt $headersSai.Count; $c++) {
        $cell = $wsSaidas.Cells.Item(3, $c + 1)
        $cell.Value2 = $headersSai[$c]
        $cell.Font.Bold = $true
        $cell.Font.Color = $cPink
        $cell.Interior.Color = $cHeader
        $cell.HorizontalAlignment = -4108
    }

    for ($r = 4; $r -le 53; $r++) {
        $wsSaidas.Cells.Item($r, 8).FormulaLocal = '=SE(OU(F' + $r + '="";G' + $r + '="");"";F' + $r + '*G' + $r + ')'
        $wsSaidas.Cells.Item($r, 10).FormulaLocal = '=SE(A' + $r + '="";"";TEXTO(A' + $r + ';"mm/aaaa"))'
        if ($r % 2 -eq 0) { $wsSaidas.Range("A$r`:K$r").Interior.Color = $cLight }
    }

    $exemplosSai = @(
        @("2026-07-01", "Farinha de trigo 5kg", "Custo Variavel", "Estoque Alimenticio", "Atacadao", 4, 18.90, "PIX", ""),
        @("2026-07-01", "Caixas para bolo", "Custo Variavel", "Embalagens", "Embalagens Sul", 50, 2.50, "PIX", ""),
        @("2026-07-02", "Botijao de gas P13", "Despesa Variavel", "Gas de Cozinha", "Gas Local", 1, 110, "Dinheiro", ""),
        @("2026-07-05", "Conta de luz junho", "Despesa Fixa", "Conta de Luz", "CEMIG", 1, 280, "Boleto", ""),
        @("2026-07-05", "Aluguel sala comercial", "Despesa Fixa", "Aluguel", "Imobiliaria", 1, 1500, "Transferencia", ""),
        @("2026-07-06", "Anuncio Instagram Ads", "Investimento", "Marketing e Publicidade", "Meta Ads", 1, 200, "Credito", "Campanha doces"),
        @("2026-07-07", "Batedeira planetaria", "Investimento", "Equipamentos", "Magazine", 1, 890, "Credito", "Parcelado 5x"),
        @("2026-07-08", "Taxa iFood semana", "Custo Variavel", "Taxas de Delivery (iFood/Rappi)", "iFood", 1, 95.40, "iFood (repasse)", ""),
        @("2026-07-08", "Conta de agua", "Despesa Fixa", "Conta de Agua", "COPASA", 1, 85, "Boleto", ""),
        @("2026-07-09", "Chocolate nobre 1kg", "Custo Variavel", "Estoque Alimenticio", "Distribuidora Doce", 3, 65, "PIX", "")
    )
    for ($i = 0; $i -lt $exemplosSai.Count; $i++) {
        $r = 4 + $i
        $ex = $exemplosSai[$i]
        $wsSaidas.Cells.Item($r, 1).NumberFormat = "dd/mm/yyyy"
        $wsSaidas.Cells.Item($r, 1).Formula = [datetime]::ParseExact($ex[0], "yyyy-MM-dd", $null).ToString("yyyy-MM-dd")
        $wsSaidas.Cells.Item($r, 2).Value2 = [string]$ex[1]
        $wsSaidas.Cells.Item($r, 3).Value2 = [string]$ex[2]
        $wsSaidas.Cells.Item($r, 4).Value2 = [string]$ex[3]
        $wsSaidas.Cells.Item($r, 5).Value2 = [string]$ex[4]
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $wsSaidas.Cells.Item($r, 6).Value2 = ([double]$ex[5]).ToString($inv)
        $wsSaidas.Cells.Item($r, 7).Value2 = ([double]$ex[6]).ToString($inv)
        $wsSaidas.Cells.Item($r, 9).Value2 = [string]$ex[7]
        $wsSaidas.Cells.Item($r, 11).Value2 = [string]$ex[8]
    }

    $wsSaidas.Range("A4:A53").NumberFormat = "dd/mm/yyyy"
    $wsSaidas.Range("G4:G53").NumberFormat = "#,##0.00"
    $wsSaidas.Range("H4:H53").NumberFormat = '"R$"#,##0.00'

    $dv = $wsSaidas.Range("C4:C53").Validation
    $dv.Delete()
    [void]$dv.Add(3, 1, 1, "=Categorias!`$B`$4:`$B`$7")
    $dv.IgnoreBlank = $true
    $dv.InCellDropdown = $true

    $dv = $wsSaidas.Range("D4:D53").Validation
    $dv.Delete()
    [void]$dv.Add(3, 1, 1, "=Categorias!`$C`$4:`$C`$27")
    $dv.IgnoreBlank = $true
    $dv.InCellDropdown = $true

    $dv = $wsSaidas.Range("I4:I53").Validation
    $dv.Delete()
    [void]$dv.Add(3, 1, 1, "=Categorias!`$D`$4:`$D`$11")
    $dv.IgnoreBlank = $true
    $dv.InCellDropdown = $true

    $wsSaidas.Cells.Item(55, 7).Value2 = "TOTAL SAIDAS:"
    $wsSaidas.Cells.Item(55, 7).Font.Bold = $true
    $wsSaidas.Cells.Item(55, 8).Formula = "=SUM(H4:H53)"
    $wsSaidas.Cells.Item(55, 8).Font.Bold = $true
    $wsSaidas.Cells.Item(55, 8).NumberFormat = '"R$"#,##0.00'
    $wsSaidas.Cells.Item(55, 8).Interior.Color = $cYellow

    $wsSaidas.Columns.Item(1).ColumnWidth = 12
    $wsSaidas.Columns.Item(2).ColumnWidth = 26
    $wsSaidas.Columns.Item(3).ColumnWidth = 16
    $wsSaidas.Columns.Item(4).ColumnWidth = 28
    $wsSaidas.Columns.Item(5).ColumnWidth = 20
    $wsSaidas.Columns.Item(6).ColumnWidth = 8
    $wsSaidas.Columns.Item(7).ColumnWidth = 18
    $wsSaidas.Columns.Item(8).ColumnWidth = 16
    $wsSaidas.Columns.Item(9).ColumnWidth = 16
    $wsSaidas.Columns.Item(10).ColumnWidth = 10
    $wsSaidas.Columns.Item(11).ColumnWidth = 20
    [void]$wsSaidas.Range("A3:K3").AutoFilter()

    # ========== ESTOQUE ==========
    $wsEstoque.Tab.Color = $cBlue
    $wsEstoque.Cells.Item(1, 1).Value2 = "$marca  |  CONTROLE DE ESTOQUE"
    [void]$wsEstoque.Range("A1:L1").Merge()
    $wsEstoque.Range("A1").Font.Bold = $true
    $wsEstoque.Range("A1").Font.Size = 14
    $wsEstoque.Range("A1").Font.Name = "Georgia"
    $wsEstoque.Range("A1").Font.Color = $cPink
    $wsEstoque.Range("A1:L1").Interior.Color = $cHeader
    $wsEstoque.Range("A1:L1").RowHeight = 32
    $wsEstoque.Range("A1").HorizontalAlignment = -4108
    $wsEstoque.Tab.Color = $cBlue

    $headersEst = @(
        "Item / Insumo", "Categoria", "Unidade", "Qtd Atual", "Qtd Minima",
        "Status", "Custo Unit. (R$)", "Valor em Estoque (R$)",
        "Validade", "Fornecedor", "Ultima Compra", "Observacoes"
    )
    for ($c = 0; $c -lt $headersEst.Count; $c++) {
        $cell = $wsEstoque.Cells.Item(3, $c + 1)
        $cell.Value2 = $headersEst[$c]
        $cell.Font.Bold = $true
        $cell.Font.Color = $cPink
        $cell.Interior.Color = $cHeader
        $cell.HorizontalAlignment = -4108
    }

    for ($r = 4; $r -le 43; $r++) {
        $wsEstoque.Cells.Item($r, 6).FormulaLocal = '=SE(D' + $r + '="";"";SE(D' + $r + '<=0;"ESGOTADO";SE(D' + $r + '<=E' + $r + ';"BAIXO";"OK")))'
        $wsEstoque.Cells.Item($r, 8).FormulaLocal = '=SE(OU(D' + $r + '="";G' + $r + '="");"";D' + $r + '*G' + $r + ')'
        if ($r % 2 -eq 0) { $wsEstoque.Range("A$r`:L$r").Interior.Color = $cLight }
    }

    $exemplosEst = @(
        @("Farinha de trigo", "Farinhas e Amidos", "kg", 12, 5, 4.50, "2026-12-01", "Atacadao", "2026-07-01", ""),
        @("Acucar cristal", "Acucares e Adocantes", "kg", 8, 4, 3.20, "2027-01-01", "Atacadao", "2026-07-01", ""),
        @("Leite integral", "Laticinios", "L", 6, 4, 5.80, "2026-07-28", "Mercado", "2026-07-20", "Refrigerar"),
        @("Ovos", "Ovos", "dz", 3, 2, 12.00, "2026-08-05", "Granja", "2026-07-18", ""),
        @("Chocolate meio amargo", "Chocolates e Cacau", "kg", 2, 1.5, 65.00, "2026-11-01", "Distribuidora Doce", "2026-07-09", ""),
        @("Morango fresco", "Frutas Frescas", "kg", 1.2, 1, 18.00, "2026-07-26", "Hortifruti", "2026-07-24", "Usar rapido"),
        @("Essencia de baunilha", "Essencias e Aromas", "ml", 200, 50, 0.15, "2027-06-01", "Emporio", "2026-06-15", ""),
        @("Caixa bolo 1kg", "Embalagens", "un", 35, 20, 2.50, "", "Embalagens Sul", "2026-07-01", ""),
        @("Forminha brigadeiro n5", "Embalagens", "un", 400, 200, 0.08, "", "Embalagens Sul", "2026-06-20", ""),
        @("Manteiga sem sal", "Laticinios", "kg", 1.5, 1, 32.00, "2026-08-15", "Mercado", "2026-07-15", ""),
        @("Creme de leite", "Laticinios", "un", 8, 6, 3.50, "2026-09-01", "Atacadao", "2026-07-10", ""),
        @("Granulado colorido", "Decoracao (sprinkles, flores)", "kg", 0.8, 0.5, 22.00, "2027-03-01", "Emporio", "2026-05-01", "")
    )
    for ($i = 0; $i -lt $exemplosEst.Count; $i++) {
        $r = 4 + $i
        $ex = $exemplosEst[$i]
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $wsEstoque.Cells.Item($r, 1).Value2 = [string]$ex[0]
        $wsEstoque.Cells.Item($r, 2).Value2 = [string]$ex[1]
        $wsEstoque.Cells.Item($r, 3).Value2 = [string]$ex[2]
        $wsEstoque.Cells.Item($r, 4).Value2 = ([double]$ex[3]).ToString($inv)
        $wsEstoque.Cells.Item($r, 5).Value2 = ([double]$ex[4]).ToString($inv)
        $wsEstoque.Cells.Item($r, 7).Value2 = ([double]$ex[5]).ToString($inv)
        if ($ex[6] -ne "") {
            $wsEstoque.Cells.Item($r, 9).NumberFormat = "dd/mm/yyyy"
            $wsEstoque.Cells.Item($r, 9).Formula = [datetime]::ParseExact($ex[6], "yyyy-MM-dd", $null).ToString("yyyy-MM-dd")
        }
        $wsEstoque.Cells.Item($r, 10).Value2 = [string]$ex[7]
        if ($ex[8] -ne "") {
            $wsEstoque.Cells.Item($r, 11).NumberFormat = "dd/mm/yyyy"
            $wsEstoque.Cells.Item($r, 11).Formula = [datetime]::ParseExact($ex[8], "yyyy-MM-dd", $null).ToString("yyyy-MM-dd")
        }
        $wsEstoque.Cells.Item($r, 12).Value2 = [string]$ex[9]
    }

    $wsEstoque.Range("G4:G43").NumberFormat = "#,##0.00"
    $wsEstoque.Range("H4:H43").NumberFormat = '"R$"#,##0.00'
    $wsEstoque.Range("I4:I43").NumberFormat = "dd/mm/yyyy"
    $wsEstoque.Range("K4:K43").NumberFormat = "dd/mm/yyyy"
    $wsEstoque.Range("D4:E43").NumberFormat = "0.00"

    $dv = $wsEstoque.Range("B4:B43").Validation
    $dv.Delete()
    [void]$dv.Add(3, 1, 1, "=Categorias!`$F`$4:`$F`$20")
    $dv.IgnoreBlank = $true
    $dv.InCellDropdown = $true

    $dv = $wsEstoque.Range("C4:C43").Validation
    $dv.Delete()
    [void]$dv.Add(3, 1, 1, "=Categorias!`$E`$4:`$E`$11")
    $dv.IgnoreBlank = $true
    $dv.InCellDropdown = $true

    $rngStatus = $wsEstoque.Range("F4:F43")
    $cf = $rngStatus.FormatConditions.Add(1, 3, "BAIXO")
    $cf.Interior.Color = (RGB 255 200 100)
    $cf.Font.Bold = $true
    $cf = $rngStatus.FormatConditions.Add(1, 3, "ESGOTADO")
    $cf.Interior.Color = (RGB 255 150 150)
    $cf.Font.Bold = $true
    $cf = $rngStatus.FormatConditions.Add(1, 3, "OK")
    $cf.Interior.Color = (RGB 180 230 180)

    $wsEstoque.Cells.Item(45, 7).Value2 = "VALOR TOTAL ESTOQUE:"
    $wsEstoque.Cells.Item(45, 7).Font.Bold = $true
    $wsEstoque.Cells.Item(45, 8).Formula = "=SUM(H4:H43)"
    $wsEstoque.Cells.Item(45, 8).Font.Bold = $true
    $wsEstoque.Cells.Item(45, 8).NumberFormat = '"R$"#,##0.00'
    $wsEstoque.Cells.Item(45, 8).Interior.Color = $cYellow

    $wsEstoque.Cells.Item(46, 7).Value2 = "Itens com estoque baixo:"
    $wsEstoque.Cells.Item(46, 8).Formula = '=COUNTIF(F4:F43,"BAIXO")+COUNTIF(F4:F43,"ESGOTADO")'
    $wsEstoque.Cells.Item(46, 8).Font.Bold = $true

    $widthsEst = @(24, 26, 10, 10, 10, 12, 14, 18, 12, 18, 14, 18)
    for ($c = 0; $c -lt $widthsEst.Count; $c++) {
        $wsEstoque.Columns.Item($c + 1).ColumnWidth = $widthsEst[$c]
    }
    [void]$wsEstoque.Range("A3:L3").AutoFilter()

    # ========== FLUXO MENSAL ==========
    $wsFluxo.Tab.Color = $cAccent
    $wsFluxo.Cells.Item(1, 1).Value2 = "$marca  |  FLUXO DE CAIXA MENSAL"
    [void]$wsFluxo.Range("A1:E1").Merge()
    $wsFluxo.Range("A1").Font.Bold = $true
    $wsFluxo.Range("A1").Font.Size = 14
    $wsFluxo.Range("A1").Font.Name = "Georgia"
    $wsFluxo.Range("A1").Font.Color = $cPink
    $wsFluxo.Range("A1:E1").Interior.Color = $cHeader
    $wsFluxo.Range("A1").HorizontalAlignment = -4108
    $wsFluxo.Range("A1:E1").RowHeight = 32
    $wsFluxo.Tab.Color = $cAccent

    $wsFluxo.Cells.Item(3, 1).Value2 = "Mes/Ano"
    $wsFluxo.Cells.Item(3, 2).Value2 = "Total Entradas (R$)"
    $wsFluxo.Cells.Item(3, 3).Value2 = "Total Saidas (R$)"
    $wsFluxo.Cells.Item(3, 4).Value2 = "Saldo do Mes (R$)"
    $wsFluxo.Cells.Item(3, 5).Value2 = "Saldo Acumulado (R$)"
    $wsFluxo.Range("A3:E3").Font.Bold = $true
    $wsFluxo.Range("A3:E3").Font.Color = $cWhite
    $wsFluxo.Range("A3:E3").Interior.Color = $cAccent

    $meses = @("01/2026","02/2026","03/2026","04/2026","05/2026","06/2026","07/2026","08/2026","09/2026","10/2026","11/2026","12/2026")
    $wsFluxo.Range("A4:A15").NumberFormat = "@"
    for ($i = 0; $i -lt 12; $i++) {
        $r = 4 + $i
        $wsFluxo.Cells.Item($r, 1).NumberFormat = "@"
        $wsFluxo.Cells.Item($r, 1).Value2 = [string]$meses[$i]
        $wsFluxo.Cells.Item($r, 2).Formula = "=SUMIF(Entradas!I:I,A$r,Entradas!G:G)"
        $wsFluxo.Cells.Item($r, 3).Formula = "=SUMIF(Saidas!J:J,A$r,Saidas!H:H)"
        $wsFluxo.Cells.Item($r, 4).Formula = "=B$r-C$r"
        if ($i -eq 0) {
            $wsFluxo.Cells.Item($r, 5).Formula = "=D$r"
        } else {
            $prev = $r - 1
            $wsFluxo.Cells.Item($r, 5).Formula = "=E$prev+D$r"
        }
        if ($i % 2 -eq 1) { $wsFluxo.Range("A$r`:E$r").Interior.Color = $cLight }
    }

    $wsFluxo.Range("B4:E15").NumberFormat = '"R$"#,##0.00'
    $wsFluxo.Cells.Item(17, 1).Value2 = "TOTAL ANO:"
    $wsFluxo.Cells.Item(17, 1).Font.Bold = $true
    $wsFluxo.Cells.Item(17, 2).Formula = "=SUM(B4:B15)"
    $wsFluxo.Cells.Item(17, 3).Formula = "=SUM(C4:C15)"
    $wsFluxo.Cells.Item(17, 4).Formula = "=SUM(D4:D15)"
    $wsFluxo.Range("A17:E17").Font.Bold = $true
    $wsFluxo.Range("B17:E17").NumberFormat = '"R$"#,##0.00'
    $wsFluxo.Range("A17:E17").Interior.Color = $cYellow

    $wsFluxo.Columns.Item(1).ColumnWidth = 12
    $wsFluxo.Columns.Item(2).ColumnWidth = 20
    $wsFluxo.Columns.Item(3).ColumnWidth = 20
    $wsFluxo.Columns.Item(4).ColumnWidth = 18
    $wsFluxo.Columns.Item(5).ColumnWidth = 20
    $wsFluxo.Cells.Item(19, 1).Value2 = "Dica: o Mes Ref. nas abas Entradas e Saidas e preenchido automaticamente a partir da Data (formato mm/aaaa)."
    [void]$wsFluxo.Range("A19:E19").Merge()
    $wsFluxo.Range("A19").Font.Italic = $true

    # ========== DASHBOARD ==========
    $wsDash.Tab.Color = $cHeader
    # Espaco para banner + logo no topo
    $wsDash.Rows.Item(1).RowHeight = 18
    $wsDash.Rows.Item(2).RowHeight = 72
    $wsDash.Cells.Item(2, 1).Value2 = $marca
    $wsDash.Cells.Item(2, 1).Font.Name = "Georgia"
    $wsDash.Cells.Item(2, 1).Font.Bold = $true
    $wsDash.Cells.Item(2, 1).Font.Size = 28
    $wsDash.Cells.Item(2, 1).Font.Color = $cPink
    [void]$wsDash.Range("A2:H2").Merge()
    $wsDash.Range("A2:H2").Interior.Color = $cHeader
    $wsDash.Range("A2").HorizontalAlignment = -4108
    $wsDash.Range("A2").VerticalAlignment = -4108

    $wsDash.Cells.Item(3, 1).Value2 = "Controle Financeiro & Estoque  |  Uberlandia  |  @minecookie.s"
    [void]$wsDash.Range("A3:H3").Merge()
    $wsDash.Range("A3").Font.Name = "Georgia"
    $wsDash.Range("A3").Font.Size = 11
    $wsDash.Range("A3").Font.Color = $cHeader
    $wsDash.Range("A3:H3").Interior.Color = $cPink
    $wsDash.Range("A3").HorizontalAlignment = -4108
    $wsDash.Rows.Item(3).RowHeight = 22

    $wsDash.Cells.Item(5, 1).Value2 = "Mes de referencia:"
    $wsDash.Cells.Item(5, 1).Font.Bold = $true
    $wsDash.Cells.Item(5, 1).Font.Color = $cBrown
    $wsDash.Cells.Item(5, 2).NumberFormat = "@"
    $wsDash.Cells.Item(5, 2).Value2 = "07/2026"
    $wsDash.Cells.Item(5, 2).Interior.Color = $cYellow
    $wsDash.Cells.Item(5, 2).Font.Bold = $true
    [void]$wsDash.Cells.Item(5, 2).BorderAround(1, 2)
    $wsDash.Cells.Item(5, 3).Value2 = "<-- Altere aqui (ex: 07/2026). Use o mesmo formato mm/aaaa das outras abas."
    $wsDash.Cells.Item(5, 3).Font.Italic = $true
    $wsDash.Cells.Item(5, 3).Font.Size = 9

    $wsDash.Cells.Item(7, 1).Value2 = "RESUMO DO MES"
    [void]$wsDash.Range("A7:D7").Merge()
    $wsDash.Range("A7").Font.Bold = $true
    $wsDash.Range("A7").Font.Size = 12
    $wsDash.Range("A7").Font.Name = "Georgia"
    $wsDash.Range("A7").Font.Color = $cPink
    $wsDash.Range("A7:D7").Interior.Color = $cHeader

    $wsDash.Cells.Item(8, 1).Value2 = "Total de Entradas"
    $wsDash.Cells.Item(9, 1).Formula = '=SUMIF(Entradas!I:I,$B$5,Entradas!G:G)'
    $wsDash.Cells.Item(9, 1).NumberFormat = '"R$"#,##0.00'
    $wsDash.Cells.Item(9, 1).Font.Bold = $true
    $wsDash.Cells.Item(9, 1).Font.Size = 14
    $wsDash.Cells.Item(9, 1).Font.Color = $cGreen
    $wsDash.Range("A8:A9").Interior.Color = (RGB 230 245 230)

    $wsDash.Cells.Item(8, 2).Value2 = "Total de Saidas"
    $wsDash.Cells.Item(9, 2).Formula = '=SUMIF(Saidas!J:J,$B$5,Saidas!H:H)'
    $wsDash.Cells.Item(9, 2).NumberFormat = '"R$"#,##0.00'
    $wsDash.Cells.Item(9, 2).Font.Bold = $true
    $wsDash.Cells.Item(9, 2).Font.Size = 14
    $wsDash.Cells.Item(9, 2).Font.Color = $cHeader
    $wsDash.Range("B8:B9").Interior.Color = $cLight

    $wsDash.Cells.Item(8, 3).Value2 = "Saldo do Mes"
    $wsDash.Cells.Item(9, 3).Formula = "=A9-B9"
    $wsDash.Cells.Item(9, 3).NumberFormat = '"R$"#,##0.00'
    $wsDash.Cells.Item(9, 3).Font.Bold = $true
    $wsDash.Cells.Item(9, 3).Font.Size = 14
    $wsDash.Range("C8:C9").Interior.Color = $cYellow

    $wsDash.Cells.Item(8, 4).Value2 = "Valor em Estoque"
    $wsDash.Cells.Item(9, 4).Formula = "=Estoque!H45"
    $wsDash.Cells.Item(9, 4).NumberFormat = '"R$"#,##0.00'
    $wsDash.Cells.Item(9, 4).Font.Bold = $true
    $wsDash.Cells.Item(9, 4).Font.Size = 14
    $wsDash.Range("D8:D9").Interior.Color = $cPink

    $wsDash.Cells.Item(11, 1).Value2 = "RECEITAS POR FONTE (MES)"
    [void]$wsDash.Range("A11:C11").Merge()
    $wsDash.Range("A11").Font.Bold = $true
    $wsDash.Range("A11").Font.Name = "Georgia"
    $wsDash.Range("A11").Font.Color = $cPink
    $wsDash.Range("A11:C11").Interior.Color = $cHeader

    $wsDash.Cells.Item(12, 1).Value2 = "Fonte de Receita"
    $wsDash.Cells.Item(12, 2).Value2 = "Valor (R$)"
    $wsDash.Cells.Item(12, 3).Value2 = "% do Total"
    $wsDash.Range("A12:C12").Font.Bold = $true
    $wsDash.Range("A12:C12").Interior.Color = $cLight
    $wsDash.Range("A12:C12").Font.Color = $cBrown

    for ($i = 0; $i -lt $fontesReceita.Count; $i++) {
        $r = 13 + $i
        $wsDash.Cells.Item($r, 1).Value2 = $fontesReceita[$i]
        $wsDash.Cells.Item($r, 2).Formula = "=SUMIFS(Entradas!`$G:`$G,Entradas!`$I:`$I,`$B`$5,Entradas!`$C:`$C,A$r)"
        $wsDash.Cells.Item($r, 2).NumberFormat = '"R$"#,##0.00'
        $wsDash.Cells.Item($r, 3).Formula = "=IF(`$A`$9=0,0,B$r/`$A`$9)"
        $wsDash.Cells.Item($r, 3).NumberFormat = "0.0%"
        if ($i % 2 -eq 1) { $wsDash.Range("A$r`:C$r").Interior.Color = $cCream }
    }

    $wsDash.Cells.Item(23, 1).Value2 = "TOTAL"
    $wsDash.Cells.Item(23, 1).Font.Bold = $true
    $wsDash.Cells.Item(23, 2).Formula = "=SUM(B13:B22)"
    $wsDash.Cells.Item(23, 2).NumberFormat = '"R$"#,##0.00'
    $wsDash.Cells.Item(23, 2).Font.Bold = $true
    $wsDash.Cells.Item(23, 3).Formula = "=SUM(C13:C22)"
    $wsDash.Cells.Item(23, 3).NumberFormat = "0.0%"
    $wsDash.Cells.Item(23, 3).Font.Bold = $true
    $wsDash.Range("A23:C23").Interior.Color = $cPink
    $wsDash.Range("A23:C23").Font.Color = $cBrown

    $wsDash.Cells.Item(11, 5).Value2 = "SAIDAS POR TIPO (MES)"
    [void]$wsDash.Range("E11:G11").Merge()
    $wsDash.Range("E11").Font.Bold = $true
    $wsDash.Range("E11").Font.Name = "Georgia"
    $wsDash.Range("E11").Font.Color = $cPink
    $wsDash.Range("E11:G11").Interior.Color = $cHeader

    $wsDash.Cells.Item(12, 5).Value2 = "Tipo"
    $wsDash.Cells.Item(12, 6).Value2 = "Valor (R$)"
    $wsDash.Cells.Item(12, 7).Value2 = "% do Total"
    $wsDash.Range("E12:G12").Font.Bold = $true
    $wsDash.Range("E12:G12").Interior.Color = $cLight
    $wsDash.Range("E12:G12").Font.Color = $cBrown

    for ($i = 0; $i -lt $tipos.Count; $i++) {
        $r = 13 + $i
        $wsDash.Cells.Item($r, 5).Value2 = $tipos[$i]
        $wsDash.Cells.Item($r, 6).Formula = "=SUMIFS(Saidas!`$H:`$H,Saidas!`$J:`$J,`$B`$5,Saidas!`$C:`$C,E$r)"
        $wsDash.Cells.Item($r, 6).NumberFormat = '"R$"#,##0.00'
        $wsDash.Cells.Item($r, 7).Formula = "=IF(`$B`$9=0,0,F$r/`$B`$9)"
        $wsDash.Cells.Item($r, 7).NumberFormat = "0.0%"
    }

    $wsDash.Cells.Item(17, 5).Value2 = "TOTAL"
    $wsDash.Cells.Item(17, 5).Font.Bold = $true
    $wsDash.Cells.Item(17, 6).Formula = "=SUM(F13:F16)"
    $wsDash.Cells.Item(17, 6).NumberFormat = '"R$"#,##0.00'
    $wsDash.Cells.Item(17, 6).Font.Bold = $true
    $wsDash.Cells.Item(17, 7).Formula = "=SUM(G13:G16)"
    $wsDash.Cells.Item(17, 7).NumberFormat = "0.0%"
    $wsDash.Range("E17:G17").Interior.Color = $cPink

    $wsDash.Cells.Item(19, 5).Value2 = "PRINCIPAIS CATEGORIAS DE SAIDA (MES)"
    [void]$wsDash.Range("E19:G19").Merge()
    $wsDash.Range("E19").Font.Bold = $true
    $wsDash.Range("E19").Font.Name = "Georgia"
    $wsDash.Range("E19").Font.Color = $cPink
    $wsDash.Range("E19:G19").Interior.Color = $cHeader

    $wsDash.Cells.Item(20, 5).Value2 = "Categoria"
    $wsDash.Cells.Item(20, 6).Value2 = "Valor (R$)"
    $wsDash.Cells.Item(20, 7).Value2 = "% do Total"
    $wsDash.Range("E20:G20").Font.Bold = $true
    $wsDash.Range("E20:G20").Interior.Color = $cLight
    $wsDash.Range("E20:G20").Font.Color = $cBrown

    $catsDash = @(
        "Estoque Alimenticio", "Embalagens", "Gas de Cozinha", "Conta de Agua",
        "Conta de Luz", "Aluguel", "Marketing e Publicidade", "Equipamentos",
        "Taxas de Delivery (iFood/Rappi)", "Salarios e Pro-labore",
        "Transporte / Combustivel", "INSS / Impostos"
    )
    for ($i = 0; $i -lt $catsDash.Count; $i++) {
        $r = 21 + $i
        $wsDash.Cells.Item($r, 5).Value2 = $catsDash[$i]
        $wsDash.Cells.Item($r, 6).Formula = "=SUMIFS(Saidas!`$H:`$H,Saidas!`$J:`$J,`$B`$5,Saidas!`$D:`$D,E$r)"
        $wsDash.Cells.Item($r, 6).NumberFormat = '"R$"#,##0.00'
        $wsDash.Cells.Item($r, 7).Formula = "=IF(`$B`$9=0,0,F$r/`$B`$9)"
        $wsDash.Cells.Item($r, 7).NumberFormat = "0.0%"
        if ($i % 2 -eq 1) { $wsDash.Range("E$r`:G$r").Interior.Color = $cCream }
    }

    $wsDash.Cells.Item(25, 1).Value2 = "ALERTAS DE ESTOQUE"
    [void]$wsDash.Range("A25:C25").Merge()
    $wsDash.Range("A25").Font.Bold = $true
    $wsDash.Range("A25").Font.Name = "Georgia"
    $wsDash.Range("A25").Font.Color = $cPink
    $wsDash.Range("A25:C25").Interior.Color = $cHeader

    $wsDash.Cells.Item(26, 1).Value2 = "Itens OK"
    $wsDash.Cells.Item(26, 2).Formula = '=COUNTIF(Estoque!F:F,"OK")'
    $wsDash.Cells.Item(27, 1).Value2 = "Itens BAIXO"
    $wsDash.Cells.Item(27, 2).Formula = '=COUNTIF(Estoque!F:F,"BAIXO")'
    $wsDash.Cells.Item(27, 2).Font.Color = (RGB 180 100 0)
    $wsDash.Cells.Item(27, 2).Font.Bold = $true
    $wsDash.Cells.Item(28, 1).Value2 = "Itens ESGOTADO"
    $wsDash.Cells.Item(28, 2).Formula = '=COUNTIF(Estoque!F:F,"ESGOTADO")'
    $wsDash.Cells.Item(28, 2).Font.Color = $cHeader
    $wsDash.Cells.Item(28, 2).Font.Bold = $true

    $wsDash.Cells.Item(30, 1).Value2 = "INDICADORES RAPIDOS"
    [void]$wsDash.Range("A30:C30").Merge()
    $wsDash.Range("A30").Font.Bold = $true
    $wsDash.Range("A30").Font.Name = "Georgia"
    $wsDash.Range("A30").Font.Color = $cPink
    $wsDash.Range("A30:C30").Interior.Color = $cHeader

    $wsDash.Cells.Item(31, 1).Value2 = "Resultado do mes / Entradas"
    $wsDash.Cells.Item(31, 2).Formula = "=IF(A9=0,0,(A9-B9)/A9)"
    $wsDash.Cells.Item(31, 2).NumberFormat = "0.0%"
    $wsDash.Cells.Item(31, 2).Font.Bold = $true

    $wsDash.Cells.Item(32, 1).Value2 = "Ticket medio do mes"
    $wsDash.Cells.Item(32, 2).Formula = '=IF(COUNTIFS(Entradas!I:I,$B$5,Entradas!G:G,">0")=0,0,A9/COUNTIFS(Entradas!I:I,$B$5,Entradas!G:G,">0"))'
    $wsDash.Cells.Item(32, 2).NumberFormat = '"R$"#,##0.00'

    $wsDash.Cells.Item(34, 1).Value2 = "COMO USAR ESTA PLANILHA"
    [void]$wsDash.Range("A34:G34").Merge()
    $wsDash.Range("A34").Font.Bold = $true
    $wsDash.Range("A34").Font.Name = "Georgia"
    $wsDash.Range("A34").Font.Color = $cPink
    $wsDash.Range("A34:G34").Interior.Color = $cHeader

    $instrucoes = @(
        "1. Comece pela aba Categorias se quiser incluir novos canais de venda ou tipos de despesa.",
        "2. Registre cada venda na aba Entradas (use o menu suspenso em Fonte de Receita).",
        "3. Registre cada gasto na aba Saidas - separe Custo Variavel, Despesa Fixa, Investimento e Despesa Variavel.",
        "4. Atualize a aba Estoque sempre que comprar ou consumir insumos (Status alerta automaticamente).",
        "5. No Dashboard, altere a celula B5 (Mes de referencia) para ver o resumo e o % de cada fonte de receita.",
        "6. Acompanhe o Fluxo_Mensal para ver saldo acumulado ao longo do ano.",
        "7. Identidade visual baseada em @minecookie.s (Mine Cookies - Uberlandia)."
    )
    for ($i = 0; $i -lt $instrucoes.Count; $i++) {
        $wsDash.Cells.Item(35 + $i, 1).Value2 = $instrucoes[$i]
        [void]$wsDash.Range("A$(35+$i):G$(35+$i)").Merge()
        $wsDash.Cells.Item(35 + $i, 1).Font.Color = $cBrown
    }

    $wsDash.Cells.Item(43, 1).Value2 = "Protecao: celulas com formulas estao bloqueadas. Senha para desproteger: GRIA"
    $wsDash.Cells.Item(43, 1).Font.Italic = $true
    $wsDash.Cells.Item(43, 1).Font.Size = 9
    $wsDash.Cells.Item(43, 1).Font.Color = $cAccent
    [void]$wsDash.Range("A43:G43").Merge()

    # Fundo creme geral no dashboard (areas vazias)
    $wsDash.Range("A1:H45").Interior.Color = $cCream
    # Reaplicar fills de secoes principais
    $wsDash.Range("A2:H2").Interior.Color = $cHeader
    $wsDash.Range("A3:H3").Interior.Color = $cPink
    $wsDash.Range("A7:D7").Interior.Color = $cHeader
    $wsDash.Range("A8:A9").Interior.Color = (RGB 230 245 230)
    $wsDash.Range("B8:B9").Interior.Color = $cLight
    $wsDash.Range("C8:C9").Interior.Color = $cYellow
    $wsDash.Range("D8:D9").Interior.Color = $cPink
    $wsDash.Range("A11:C11").Interior.Color = $cHeader
    $wsDash.Range("A12:C12").Interior.Color = $cLight
    $wsDash.Range("A23:C23").Interior.Color = $cPink
    $wsDash.Range("E11:G11").Interior.Color = $cHeader
    $wsDash.Range("E12:G12").Interior.Color = $cLight
    $wsDash.Range("E17:G17").Interior.Color = $cPink
    $wsDash.Range("E19:G19").Interior.Color = $cHeader
    $wsDash.Range("E20:G20").Interior.Color = $cLight
    $wsDash.Range("A25:C25").Interior.Color = $cHeader
    $wsDash.Range("A30:C30").Interior.Color = $cHeader
    $wsDash.Range("A34:G34").Interior.Color = $cHeader
    $wsDash.Cells.Item(5, 2).Interior.Color = $cYellow

    $wsDash.Columns.Item(1).ColumnWidth = 36
    $wsDash.Columns.Item(2).ColumnWidth = 18
    $wsDash.Columns.Item(3).ColumnWidth = 16
    $wsDash.Columns.Item(4).ColumnWidth = 18
    $wsDash.Columns.Item(5).ColumnWidth = 32
    $wsDash.Columns.Item(6).ColumnWidth = 16
    $wsDash.Columns.Item(7).ColumnWidth = 12
    $wsDash.Columns.Item(8).ColumnWidth = 12

    # Formato moeda BR nas celulas principais do dashboard
    $moneyFmt = 'R$ #,##0.00'
    $wsDash.Range("A9:D9").NumberFormat = $moneyFmt
    $wsDash.Range("B13:B23").NumberFormat = $moneyFmt
    $wsDash.Range("F13:F17").NumberFormat = $moneyFmt
    $wsDash.Range("F21:F32").NumberFormat = $moneyFmt
    $wsDash.Cells.Item(32, 2).NumberFormat = $moneyFmt
    $wsEntradas.Range("G4:G55").NumberFormat = $moneyFmt
    $wsEntradas.Range("F4:F53").NumberFormat = "#,##0.00"
    $wsSaidas.Range("H4:H55").NumberFormat = $moneyFmt
    $wsSaidas.Range("G4:G53").NumberFormat = "#,##0.00"
    $wsEstoque.Range("H4:H45").NumberFormat = $moneyFmt
    $wsFluxo.Range("B4:E17").NumberFormat = $moneyFmt

    # Inserir logo e banner decorativo
    function Add-SheetLogo($ws, $path, $left, $top, $width, $height) {
        if (-not (Test-Path $path)) { return $null }
        $pic = $ws.Shapes.AddPicture($path, $false, $true, $left, $top, $width, $height)
        $pic.Name = "LogoMineCookies"
        $pic.Placement = 1  # xlMoveAndSize
        return $pic
    }

    [void]$wsDash.Activate()
    if (Test-Path $logoPath) {
        # Logo circular no canto esquerdo do cabecalho
        [void](Add-SheetLogo $wsDash $logoPath 8 22 58 58)
    }
    if (Test-Path $bannerPath) {
        # Banner decorativo a direita (abaixo das instrucoes)
        $ban = $wsDash.Shapes.AddPicture($bannerPath, $false, $true, 420, 480, 320, 100)
        $ban.Name = "BannerMineCookies"
        $ban.Placement = 1
    }

    # Logos menores nas demais abas (canto superior direito visual via linha 1)
    foreach ($pair in @(
        @{ Ws = $wsEntradas; Path = $logoPath },
        @{ Ws = $wsSaidas; Path = $logoPath },
        @{ Ws = $wsEstoque; Path = $logoPath },
        @{ Ws = $wsFluxo; Path = $logoPath },
        @{ Ws = $wsCat; Path = $logoPath }
    )) {
        if (Test-Path $pair.Path) {
            [void]$pair.Ws.Activate()
            [void](Add-SheetLogo $pair.Ws $pair.Path 620 4 42 42)
        }
    }

    [void]$wsEntradas.Activate()
    $excel.ActiveWindow.SplitRow = 3
    $excel.ActiveWindow.FreezePanes = $true

    [void]$wsSaidas.Activate()
    $excel.ActiveWindow.SplitRow = 3
    $excel.ActiveWindow.FreezePanes = $true

    [void]$wsEstoque.Activate()
    $excel.ActiveWindow.SplitRow = 3
    $excel.ActiveWindow.FreezePanes = $true

    [void]$wsDash.Activate()

    # Aviso de protecao ja inserido na linha 43

    # ============================================================
    # PROTECAO DE CELULAS (senha: GRIA)
    # ============================================================
    $senhaProtecao = "GRIA"

    # Dashboard: so o mes de referencia (B5)
    $wsDash.Range("B5").Locked = $false

    # Entradas
    $wsEntradas.Range("A4:F53").Locked = $false
    $wsEntradas.Range("H4:H53").Locked = $false
    $wsEntradas.Range("J4:J53").Locked = $false

    # Saidas
    $wsSaidas.Range("A4:G53").Locked = $false
    $wsSaidas.Range("I4:I53").Locked = $false
    $wsSaidas.Range("K4:K53").Locked = $false

    # Estoque
    $wsEstoque.Range("A4:E43").Locked = $false
    $wsEstoque.Range("G4:G43").Locked = $false
    $wsEstoque.Range("I4:L43").Locked = $false

    # Categorias
    $wsCat.Range("A4:A100").Locked = $false
    $wsCat.Range("B4:B100").Locked = $false
    $wsCat.Range("C4:C100").Locked = $false
    $wsCat.Range("D4:D100").Locked = $false
    $wsCat.Range("E4:E100").Locked = $false
    $wsCat.Range("F4:F100").Locked = $false

    foreach ($wsProt in @($wsDash, $wsEntradas, $wsSaidas, $wsEstoque, $wsFluxo, $wsCat)) {
        $wsProt.Protect(
            $senhaProtecao, $true, $true, $true, $false,
            $false, $false, $false, $false, $false, $false, $false, $false,
            $true, $true, $false
        )
    }

    [void]$wb.SaveAs($outputPath, 51)
    $wb.Close($false)
    Write-Host "OK: Planilha Mine Cookies criada em $outputPath (protegida com senha GRIA)"
}
catch {
    Write-Host "ERRO: $($_.Exception.Message)"
    Write-Host $_.ScriptStackTrace
    throw
}
finally {
    $excel.Quit()
    [void][System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel)
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

