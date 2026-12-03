param(
    [string]$WorkbookPath = "",
    [string]$MapPath = "",
    [switch]$Silent,
    [switch]$NoFinalMessage
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
if (-not $Silent) {
}

function Normalize-Text {
    param([object]$Value)
    if ($null -eq $Value) { return "" }
    return ([string]$Value).Trim()
}

function Show-Status {
    param([string]$Message, [int]$Current = 0, [int]$Total = 0)
    if ($Silent) { return }
    if ($Total -gt 0) {
        $percent = [Math]::Min(100, [Math]::Max(0, [int](($Current / $Total) * 100)))
        Write-Progress -Activity "Preparando envio WeChat" -Status $Message -PercentComplete $percent
        Write-Host ("[{0,3}%] {1}" -f $percent, $Message)
    } else {
        Write-Progress -Activity "Preparando envio WeChat" -Status $Message
        Write-Host "[...] $Message"
    }
}

function Write-PrepareLog {
    param([string]$Message)
    $line = "{0:yyyy-MM-dd HH:mm:ss.fff} - {1}" -f (Get-Date), $Message
    if (-not [string]::IsNullOrWhiteSpace($script:PrepareLogPath)) {
        for ($try = 1; $try -le 5; $try++) {
            try {
                [System.IO.File]::AppendAllText($script:PrepareLogPath, $line + [Environment]::NewLine, [System.Text.Encoding]::UTF8)
                break
            } catch {
                if ($try -eq 5) { break }
                Start-Sleep -Milliseconds 80
            }
        }
    }
    if ($Silent) {
        Write-Host $line
    }
}

function Invoke-ExcelAction {
    param([scriptblock]$Action)
    $lastError = $null
    for ($try = 1; $try -le 20; $try++) {
        try {
            return & $Action
        } catch {
            $lastError = $_
            Start-Sleep -Milliseconds 250
        }
    }
    throw $lastError
}

function Select-WorkbookPath {
    if ($Silent) { throw "Informe o caminho da planilha com -WorkbookPath." }
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = "Escolha a planilha Saldo cliente do dia"
    $dialog.Filter = "Planilhas Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Todos os arquivos (*.*)|*.*"
    
    $baseDir = Join-Path $PSScriptRoot "2026"
    if (-not (Test-Path -LiteralPath $baseDir)) {
        $baseDir = Join-Path $env:USERPROFILE "Dropbox\ETH\Saldo cliente\2026"
    }
    if (Test-Path -LiteralPath $baseDir) {
        $dialog.InitialDirectory = $baseDir
    }
    $dialog.Multiselect = $false

    # Create a topmost window owner to force the dialog to the front
    $form = New-Object System.Windows.Forms.Form
    $form.TopMost = $true
    $result = $dialog.ShowDialog($form)
    $form.Dispose()

    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        return $dialog.FileName
    }
    throw "Nenhuma planilha foi selecionada."
}

function Get-WorksheetByName {
    param([object]$Workbook, [string]$Name)
    foreach ($ws in @($Workbook.Worksheets)) {
        if ((Normalize-Text $ws.Name).ToUpperInvariant() -eq $Name.ToUpperInvariant()) {
            return $ws
        }
    }
    $available = @($Workbook.Worksheets | ForEach-Object { $_.Name }) -join ", "
    throw "A planilha '$($Workbook.Name)' nao tem a aba '$Name'. Abas encontradas: $available"
}

function Load-ClientMap {
    param([string]$Path)
    if ([string]::IsNullOrWhiteSpace($Path)) {
        $Path = Join-Path $PSScriptRoot "WechatClienteMap.json"
    }
    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Nao encontrei o arquivo de mapeamento:`n$Path"
    }
    $jsonObject = Get-Content -LiteralPath $Path -Raw -Encoding UTF8 | ConvertFrom-Json
    $map = @{}
    foreach ($property in $jsonObject.PSObject.Properties) {
        $map[$property.Name] = [string]$property.Value
    }
    return $map
}

function Find-DiarioBlocks {
    param([object]$Sheet)

    $blocks = New-Object System.Collections.ArrayList
    $lastRow = $Sheet.Cells($Sheet.Rows.Count, 8).End(-4162).Row

    for ($row = 1; $row -le $lastRow; $row++) {
        $label = (Normalize-Text $Sheet.Cells($row, 8).Value2).ToUpperInvariant()
        if ($label -ne "TOTAL") { continue }

        $client = Normalize-Text $Sheet.Cells($row, 6).Value2
        if ([string]::IsNullOrWhiteSpace($client)) { continue }

        $previousTotalRow = 0
        for ($prev = $row - 1; $prev -ge 1; $prev--) {
            if ((Normalize-Text $Sheet.Cells($prev, 8).Value2).ToUpperInvariant() -eq "TOTAL") {
                $previousTotalRow = $prev
                break
            }
        }

        $headerRow = 0
        for ($scan = $row - 1; $scan -gt $previousTotalRow; $scan--) {
            $f = (Normalize-Text $Sheet.Cells($scan, 6).Value2).ToUpperInvariant()
            $g = (Normalize-Text $Sheet.Cells($scan, 7).Value2).ToUpperInvariant()
            $h = (Normalize-Text $Sheet.Cells($scan, 8).Value2).ToUpperInvariant()
            if ($f -eq "DATA" -and ($g -like "HORARIO*" -or $g -like "HORÃ RIO*") -and $h -eq "BANCO") {
                $headerRow = $scan
                break
            }
            if (($f -like "HORARIO*" -or $f -like "HORÃ RIO*") -and $g -eq "BANCO" -and $h -like "TRANSFER*") {
                $headerRow = $scan
                break
            }
        }
        if ($headerRow -eq 0) { continue }

        $detailCount = [Math]::Max(0, $row - $headerRow - 1)
        $filledCount = 0
        for ($detail = $headerRow + 1; $detail -le $row - 1; $detail++) {
            $amount = Normalize-Text $Sheet.Cells($detail, 9).Value2
            $bank = Normalize-Text $Sheet.Cells($detail, 8).Value2
            if (-not [string]::IsNullOrWhiteSpace($amount) -or -not [string]::IsNullOrWhiteSpace($bank)) {
                $filledCount++
            }
        }

        if ($filledCount -le 0) { continue }

        [void]$blocks.Add([pscustomobject]@{
            Cliente = $client
            HeaderRow = $headerRow
            TotalRow = $row
            DetailCount = $detailCount
            FilledCount = $filledCount
        })
    }

    return $blocks
}

function Find-SaldoBlock {
    param([object]$Sheet, [string]$Client)

    $lastRow = $Sheet.Cells($Sheet.Rows.Count, 1).End(-4162).Row
    $lastCol = $Sheet.Cells(1, $Sheet.Columns.Count).End(-4159).Column
    if ($lastCol -lt 1) { $lastCol = 60 }

    for ($row = 1; $row -le $lastRow; $row++) {
        for ($col = 1; $col -le $lastCol; $col++) {
            $value = Normalize-Text $Sheet.Cells($row, $col).Value2
            if ($value -ne $Client) { continue }

            $label = (Normalize-Text $Sheet.Cells($row, $col + 1).Value2).ToUpperInvariant()
            if ($label -notlike "SALDO ANTIGO*") { continue }

            return [pscustomobject]@{
                StartRow = $row
                EndRow = $row + 9
                StartCol = $col
                EndCol = $col + 2
            }
        }
    }

    return $null
}

# Em 02/12/2026 a planilha veio com "Saldo Antiigo >" em todos os blocos e nenhum saldo foi gerado.
function Test-SaldoAntigoLabel {
    param([string]$Label)
    return ((Normalize-Text $Label).ToUpperInvariant() -match '^SALDO\s+ANT')
}

# Bloco do cliente: celula com o cliente, "Saldo Antigo >" a direita, 10 linhas x 3 colunas, com a linha OUT no meio.
function Get-SaldoBlocksFromValues {
    param([object[,]]$Values, [int]$BaseRow = 1, [int]$BaseCol = 1)
    $map = [ordered]@{}
    $r0 = $Values.GetLowerBound(0); $r1 = $Values.GetUpperBound(0)
    $c0 = $Values.GetLowerBound(1); $c1 = $Values.GetUpperBound(1)
    for ($r = $r0; $r -le $r1; $r++) {
        for ($c = $c0; $c -lt $c1; $c++) {
            $client = Normalize-Text $Values[$r, $c]
            if ([string]::IsNullOrWhiteSpace($client) -or $map.Contains($client)) { continue }
            if (-not (Test-SaldoAntigoLabel $Values[$r, ($c + 1)])) { continue }

            $outValue = 0.0
            for ($k = $r + 1; $k -le [Math]::Min($r + 9, $r1); $k++) {
                if ((Normalize-Text $Values[$k, ($c + 1)]).ToUpperInvariant() -ne "OUT") { continue }
                if ($c + 2 -le $c1) {
                    $raw = [string]$Values[$k, ($c + 2)]
                    $parsed = 0.0
                    if ([double]::TryParse($raw, [ref]$parsed)) { $outValue = $parsed }
                }
                break
            }

            $startRow = $BaseRow + ($r - $r0)
            $startCol = $BaseCol + ($c - $c0)
            $map[$client] = [pscustomobject]@{
                StartRow = $startRow
                EndRow = $startRow + 9
                StartCol = $startCol
                EndCol = $startCol + 2
                OutValue = $outValue
            }
        }
    }
    return $map
}

# Cliente sem bloco de IN no Diario mas com OUT no dia: recebe so o print do Saldo Clientes.
function Get-OutOnlyClients {
    param([object]$SaldoBlockMap, [string[]]$DiarioClients)
    return @($SaldoBlockMap.Keys | Where-Object { $DiarioClients -notcontains $_ -and $SaldoBlockMap[$_].OutValue -ne 0 })
}

# Divide as linhas [FirstRow..] em partes que nao passam de MaxHeight (mesma unidade de RowHeights).
function Split-RowRanges {
    param([int]$FirstRow, [double[]]$RowHeights, [double]$MaxHeight)
    $ranges = @()
    $start = $FirstRow
    $height = 0.0
    for ($i = 0; $i -lt $RowHeights.Count; $i++) {
        if ($height -gt 0 -and ($height + $RowHeights[$i]) -gt $MaxHeight) {
            $ranges += [pscustomobject]@{ Start = $start; End = $FirstRow + $i - 1 }
            $start = $FirstRow + $i
            $height = 0.0
        }
        $height += $RowHeights[$i]
    }
    $ranges += [pscustomobject]@{ Start = $start; End = $FirstRow + $RowHeights.Count - 1 }
    return $ranges
}

function Build-SaldoBlockMap {
    param([object]$Sheet)

    Write-PrepareLog "Indexando aba Saldo Clientes inicio"
    $usedRange = $Sheet.UsedRange
    $values = $usedRange.Value2
    if ($null -eq $values) {
        Write-PrepareLog "Indexando aba Saldo Clientes fim - vazio"
        return [ordered]@{}
    }
    $map = Get-SaldoBlocksFromValues -Values $values -BaseRow $usedRange.Row -BaseCol $usedRange.Column
    Write-PrepareLog "Indexando aba Saldo Clientes fim - $($map.Count) blocos"
    return $map
}

function ColumnName {
    param([int]$Column)
    $name = ""
    while ($Column -gt 0) {
        $mod = ($Column - 1) % 26
        $name = [char](65 + $mod) + $name
        $Column = [math]::Floor(($Column - $mod) / 26)
    }
    return $name
}

# Metodo robusto para exportar range como imagem usando Clipboard (evita bugs do Chart.Export em ranges grandes)
function Export-RangeToImage {
    param(
        [object]$Sheet,
        [string]$Address,
        [string]$OutputPath,
        [int]$Zoom = 100,
        [bool]$DisplayGridlines = $false
    )

    Write-PrepareLog "Exportando imagem ($Zoom%): $Address -> $OutputPath"
    $range = $Sheet.Range($Address)
    $Sheet.Activate() | Out-Null
    
    $window = $Sheet.Application.ActiveWindow
    $oldZoom = 100
    $oldGrid = $true
    if ($null -ne $window) {
        $oldZoom = $window.Zoom
        $oldGrid = $window.DisplayGridlines
        $window.DisplayGridlines = $DisplayGridlines
        $window.Zoom = $Zoom
        $window.ScrollRow = [Math]::Max(1, $range.Row - 2)
        $window.ScrollColumn = [Math]::Max(1, $range.Column - 1)
    }
    
    $range.Select() | Out-Null
    [System.Windows.Forms.Clipboard]::Clear()
    Start-Sleep -Milliseconds 400
    
    Write-PrepareLog "CopyPicture inicio: $Address"
    # xlScreen = 1, xlBitmap = 2
    Invoke-ExcelAction { $range.CopyPicture(1, 2) | Out-Null }
    Write-PrepareLog "CopyPicture fim: $Address"
    
    Start-Sleep -Milliseconds 600
    
    $img = $null
    for ($i = 1; $i -le 5; $i++) {
        $img = [System.Windows.Forms.Clipboard]::GetImage()
        if ($null -ne $img) { break }
        Write-PrepareLog "Clipboard vazio, tentando novamente ($i/5)..."
        Start-Sleep -Milliseconds 300
    }

    if ($null -ne $img) {
        Write-PrepareLog "Clipboard: imagem obtida $($img.Width)x$($img.Height)"
        $img.Save($OutputPath, [System.Drawing.Imaging.ImageFormat]::Png)
        $img.Dispose()
        Write-PrepareLog "Clipboard: salvo em $OutputPath"
    } else {
        Write-PrepareLog "AVISO: Clipboard falhou apos retentativas, tentando metodo Chart (Fallback)"
        $chartObject = $Sheet.ChartObjects().Add($range.Left, $range.Top, $range.Width + 4, $range.Height + 4)
        try {
            $chart = $chartObject.Chart
            $chartObject.Activate() | Out-Null
            $chart.ChartArea.Border.LineStyle = -4142
            Start-Sleep -Milliseconds 300
            Invoke-ExcelAction { $chart.Paste() | Out-Null }
            Start-Sleep -Milliseconds 300
            Invoke-ExcelAction { $chart.Export($OutputPath, "PNG") | Out-Null }
        } finally {
            $chartObject.Delete() | Out-Null
        }
    }
    
    if ($null -ne $window) {
        $window.Zoom = $oldZoom
        $window.DisplayGridlines = $oldGrid
    }
}

function Get-ImageHeight {
    param([string]$Path)
    $image = [System.Drawing.Image]::FromFile($Path)
    try { return $image.Height } finally { $image.Dispose() }
}

# O WeChat 3.9 nao cola imagem muito alta: 7694 px colou, 10702 e 12046 px nao (01/12 e 02/12/2026, clientes 652 e 1).
# Acima de MaxHeightPx, exporta o bloco em partes cortadas entre linhas.
function Export-ComprovanteImages {
    param([object]$Sheet, [int]$HeaderRow, [int]$TotalRow, [string]$OutputDir, [string]$SafeClient, [int]$MaxHeightPx = 8000)
    $fullPath = Join-Path $OutputDir ("{0}_comprovantes.png" -f $SafeClient)
    Export-RangeToImage -Sheet $Sheet -Address "E$($HeaderRow):I$($TotalRow)" -OutputPath $fullPath -Zoom 100 -DisplayGridlines $false
    $heightPx = Get-ImageHeight $fullPath
    if ($heightPx -le $MaxHeightPx) { return @($fullPath) }

    $rowHeights = @(for ($row = $HeaderRow; $row -le $TotalRow; $row++) { [double]$Sheet.Rows.Item($row).Height })
    $totalPoints = ($rowHeights | Measure-Object -Sum).Sum
    $maxPoints = 0.95 * $MaxHeightPx * $totalPoints / $heightPx
    $ranges = @(Split-RowRanges -FirstRow $HeaderRow -RowHeights $rowHeights -MaxHeight $maxPoints)
    Write-PrepareLog "Imagem com $heightPx px de altura: o WeChat nao cola, dividindo em $($ranges.Count) partes"
    Remove-Item -LiteralPath $fullPath

    $paths = @()
    for ($part = 1; $part -le $ranges.Count; $part++) {
        $range = $ranges[$part - 1]
        $partPath = Join-Path $OutputDir ("{0}_comprovantes_{1}de{2}.png" -f $SafeClient, $part, $ranges.Count)
        Export-RangeToImage -Sheet $Sheet -Address "E$($range.Start):I$($range.End)" -OutputPath $partPath -Zoom 100 -DisplayGridlines $false
        $paths += $partPath
    }
    return $paths
}

function Export-SaldoImage {
    param([object]$Sheet, [object]$SaldoBlock, [string]$OutputPath)
    $saldoAddress = "{0}{1}:{2}{3}" -f (ColumnName $SaldoBlock.StartCol), $SaldoBlock.StartRow, (ColumnName $SaldoBlock.EndCol), $SaldoBlock.EndRow
    Write-PrepareLog "Saldo - $saldoAddress"
    # Alta qualidade - zoom 200% + clipboard direto
    Export-RangeToImage -Sheet $Sheet -Address $saldoAddress -OutputPath $OutputPath -Zoom 200 -DisplayGridlines $true
}

if ($MyInvocation.InvocationName -eq '.') { return }

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) {
    $WorkbookPath = Select-WorkbookPath
}

$WorkbookPath = (Resolve-Path -LiteralPath $WorkbookPath).Path
$clientMap = Load-ClientMap -Path $MapPath
$saldoClientesOpcional = @("VALEG")

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $true
$excel.DisplayAlerts = $false
$workbook = $null
$script:PrepareLogPath = ""
$excelProcessId = $null

try {
    try {
        $excelHwnd = [IntPtr]$excel.Hwnd
        $excelProcess = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq $excelHwnd } | Select-Object -First 1
        if ($null -ne $excelProcess) { $excelProcessId = $excelProcess.Id }
    } catch {}

    Show-Status "Abrindo planilha..."
    $workbook = $excel.Workbooks.Open($WorkbookPath)
    $diario = Get-WorksheetByName -Workbook $workbook -Name "Diario"
    $saldoClientes = Get-WorksheetByName -Workbook $workbook -Name "Saldo Clientes"

    $baseDir = Split-Path -Parent $WorkbookPath
    $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $outputDir = Join-Path $baseDir "WeChat_Envio_$stamp"
    New-Item -ItemType Directory -Path $outputDir | Out-Null
    $script:PrepareLogPath = Join-Path $outputDir "preparar_wechat_log.txt"
    Write-PrepareLog "Inicio"
    Write-PrepareLog "Planilha: $WorkbookPath"
    Write-PrepareLog "Pasta saida: $outputDir"

    Show-Status "Localizando blocos preenchidos..."
    $blocks = @(Find-DiarioBlocks -Sheet $diario)
    if ($blocks.Count -eq 0) {
        throw "Nao encontrei blocos preenchidos na aba Diario."
    }
    Write-PrepareLog "Blocos preenchidos no Diario: $($blocks.Count)"
    $saldoBlockMap = Build-SaldoBlockMap -Sheet $saldoClientes

    $queue = New-Object System.Collections.ArrayList
    $review = New-Object System.Collections.ArrayList
    $saldoReview = New-Object System.Collections.ArrayList

    $index = 0
    foreach ($block in $blocks) {
        $index++
        $client = $block.Cliente
        Show-Status "Gerando imagem do cliente $client ($index de $($blocks.Count))..." $index $blocks.Count
        Write-PrepareLog "Cliente $client ($index/$($blocks.Count)) inicio - Diario linhas $($block.HeaderRow):$($block.TotalRow)"

        $groupName = ""
        if ($clientMap.ContainsKey($client)) {
            $groupName = [string]$clientMap[$client]
        }

        $safeClient = ($client -replace '[\\/:*?"<>|]', '_')
        $saldoImagePath = Join-Path $outputDir ("{0}_saldo.png" -f $safeClient)
        Write-PrepareLog "Cliente $client - comprovantes inicio"
        $imagePaths = @(Export-ComprovanteImages -Sheet $diario -HeaderRow $block.HeaderRow -TotalRow $block.TotalRow -OutputDir $outputDir -SafeClient $safeClient)
        Write-PrepareLog "Cliente $client - comprovantes fim"

        $saldoStatus = "OK"
        if (-not $saldoBlockMap.Contains($client)) {
            if ($saldoClientesOpcional -contains $client) {
                $saldoStatus = "NAO_PRECISA"
            } else {
                $saldoStatus = "REVISAR_SALDO_CLIENTES"
            }
            $saldoImagePath = ""
        } else {
            Export-SaldoImage -Sheet $saldoClientes -SaldoBlock $saldoBlockMap[$client] -OutputPath $saldoImagePath
        }

        $status = if ([string]::IsNullOrWhiteSpace($groupName)) { "REVISAR_MAPEAMENTO" } else { "OK" }
        $item = [pscustomobject]@{
            Ordem = $index
            Cliente = $client
            GrupoWeChat = $groupName
            Status = $status
            StatusSaldo = $saldoStatus
            Comprovantes = $block.FilledCount
            # Mais de uma imagem (bloco alto dividido) fica separada por "|".
            Imagem = ($imagePaths -join "|")
            ImagemSaldo = $saldoImagePath
        }

        [void]$queue.Add($item)
        if ($status -ne "OK") { [void]$review.Add($item) }
        if ($saldoStatus -ne "OK") { [void]$saldoReview.Add($item) }
        Write-PrepareLog "Cliente $client fim - status=$status statusSaldo=$saldoStatus"
    }

    $outOnly = @(Get-OutOnlyClients -SaldoBlockMap $saldoBlockMap -DiarioClients @($blocks | ForEach-Object { $_.Cliente }))
    Write-PrepareLog ("Clientes so com OUT (sem IN no Diario): {0}" -f ($outOnly -join ", "))
    foreach ($client in $outOnly) {
        $index++
        Show-Status "Gerando saldo do cliente $client (so OUT)..."
        $groupName = if ($clientMap.ContainsKey($client)) { [string]$clientMap[$client] } else { "" }
        $saldoImagePath = Join-Path $outputDir ("{0}_saldo.png" -f ($client -replace '[\\/:*?"<>|]', '_'))
        Export-SaldoImage -Sheet $saldoClientes -SaldoBlock $saldoBlockMap[$client] -OutputPath $saldoImagePath
        $status = if ([string]::IsNullOrWhiteSpace($groupName)) { "REVISAR_MAPEAMENTO" } else { "OK" }
        $item = [pscustomobject]@{
            Ordem = $index
            Cliente = $client
            GrupoWeChat = $groupName
            Status = $status
            StatusSaldo = "SO_OUT"
            Comprovantes = 0
            Imagem = ""
            ImagemSaldo = $saldoImagePath
        }
        [void]$queue.Add($item)
        if ($status -ne "OK") { [void]$review.Add($item) }
        Write-PrepareLog "Cliente $client (so OUT) fim - status=$status"
    }

    $queuePath = Join-Path $outputDir "fila_envio_wechat.csv"
    $queue | Export-Csv -LiteralPath $queuePath -NoTypeInformation -Encoding UTF8

    $previewPath = Join-Path $outputDir "Conferir_Imagens.html"
    $htmlRows = foreach ($item in $queue) {
        $comprovantesHtml = @(([string]$item.Imagem -split '\|') | Where-Object { $_ } | ForEach-Object {
                "<img src=""$([System.IO.Path]::GetFileName($_))"" alt=""Comprovantes"">"
            }) -join "`n"
        if (-not $comprovantesHtml) { $comprovantesHtml = "<p><strong>Sem IN no dia (so OUT).</strong></p>" }
        $saldoImageName = if ([string]::IsNullOrWhiteSpace($item.ImagemSaldo)) { "" } else { [System.IO.Path]::GetFileName($item.ImagemSaldo) }
        $group = [System.Net.WebUtility]::HtmlEncode($item.GrupoWeChat)
        $client = [System.Net.WebUtility]::HtmlEncode($item.Cliente)
        $status = [System.Net.WebUtility]::HtmlEncode($item.Status)
        $statusSaldo = [System.Net.WebUtility]::HtmlEncode($item.StatusSaldo)
        $saldoHtml = if ([string]::IsNullOrWhiteSpace($saldoImageName)) { "<p><strong>Sem imagem de Saldo Clientes.</strong></p>" } else { "<img src=""$saldoImageName"" alt=""Saldo Cliente $client"">" }
        @"
<section class="item">
  <div class="meta">
    <strong>Cliente $client</strong>
    <span>Grupo: $group</span>
    <span>Status: $status</span>
    <span>Saldo Clientes: $statusSaldo</span>
  </div>
  <h2>Comprovantes Diario</h2>
  $comprovantesHtml
  <h2>Saldo Clientes</h2>
  $saldoHtml
</section>
"@
    }

    @"
<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <title>Conferir Imagens WeChat</title>
  <style>
    body { font-family: Arial, sans-serif; margin: 24px; background: #f4f4f4; color: #111; }
    h1 { font-size: 22px; margin: 0 0 18px; }
    .item { background: white; border: 1px solid #ccc; margin: 0 0 24px; padding: 14px; }
    .meta { display: flex; gap: 18px; flex-wrap: wrap; margin-bottom: 12px; font-size: 15px; }
    img { max-width: 100%; height: auto; border: 1px solid #222; display: block; }
    h2 { font-size: 16px; margin: 14px 0 8px; }
  </style>
</head>
<body>
  <h1>Conferir Imagens WeChat</h1>
  $($htmlRows -join "`n")
</body>
</html>
"@ | Set-Content -LiteralPath $previewPath -Encoding UTF8

    $saldoWarning = ""
    if ($saldoReview.Count -gt 0) {
        $saldoWarning = "ATENCAO: {0} cliente(s) SEM imagem de saldo: {1}`nConfira na aba Saldo Clientes o bloco desses clientes (cliente + 'Saldo Antigo >')." -f
            $saldoReview.Count, (($saldoReview | ForEach-Object { $_.Cliente }) -join ", ")
        Write-PrepareLog $saldoWarning
    }
    $outOnlyLine = if ($outOnly.Count -gt 0) { "So OUT no dia (vai so o saldo): $($outOnly -join ', ')" } else { "" }

    $summaryPath = Join-Path $outputDir "LEIA_ME.txt"
    @(
        "Pacote de envio WeChat",
        "Planilha: $WorkbookPath",
        "Pasta: $outputDir",
        "Blocos encontrados: $($blocks.Count)",
        "Pendentes de mapeamento: $($review.Count)",
        "Sem bloco em Saldo Clientes: $($saldoReview.Count)",
        $outOnlyLine,
        $saldoWarning,
        "",
        "Abra Conferir_Imagens.html para ver todas as imagens no navegador.",
        "Use o arquivo fila_envio_wechat.csv para conferir cliente -> grupo -> imagem.",
        "Depois rode Enviar WeChat Seguro.bat e selecione esse CSV."
    ) | Set-Content -LiteralPath $summaryPath -Encoding UTF8
    Write-PrepareLog "Arquivos finais gravados"

    Show-Status "Concluido."
    if (-not $Silent) {
        Write-Progress -Activity "Preparando envio WeChat" -Completed
        if (-not $NoFinalMessage) {
            $message = "Pacote WeChat criado em:`n$outputDir`n`nPendentes de mapeamento: $($review.Count)`nSem bloco em Saldo Clientes: $($saldoReview.Count)"
            if ($outOnlyLine) { $message += "`n$outOnlyLine" }
            if ($saldoWarning) { $message += "`n`n$saldoWarning" }
            $message += "`n`nPara conferir, abra Conferir_Imagens.html."
            $icon = if ($saldoWarning) { [System.Windows.Forms.MessageBoxIcon]::Warning } else { [System.Windows.Forms.MessageBoxIcon]::Information }
            [System.Windows.Forms.MessageBox]::Show($message, "Preparar WeChat", [System.Windows.Forms.MessageBoxButtons]::OK, $icon) | Out-Null
        }
    } else {
        Write-Host "Pacote WeChat criado em: $outputDir"
        Write-Host "Fila: $queuePath"
        Write-Host "Conferencia: $previewPath"
        if ($outOnlyLine) { Write-Host $outOnlyLine }
        if ($saldoWarning) { Write-Host $saldoWarning }
    }
    Write-PrepareLog "Concluido"
} catch {
    Write-PrepareLog "ERRO: $($_.Exception.Message)"
    if (-not $Silent -and -not $NoFinalMessage) {
        [System.Windows.Forms.MessageBox]::Show($_.Exception.Message, "Erro ao preparar WeChat") | Out-Null
    }
    throw
} finally {
    try { $excel.DisplayAlerts = $true } catch {}
    try {
        if ($null -ne $workbook) { $workbook.Close($false) | Out-Null }
    } catch {}
    try { $excel.Quit() | Out-Null } catch {}
    try {
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($workbook)
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    } catch {}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($null -ne $excelProcessId) {
        Start-Sleep -Milliseconds 800
        $stillRunning = Get-Process -Id $excelProcessId -ErrorAction SilentlyContinue
        if ($null -ne $stillRunning) {
            Stop-Process -Id $excelProcessId -Force -ErrorAction SilentlyContinue
        }
    }
}
