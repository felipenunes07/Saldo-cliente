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

            # Movimento do dia: qualquer valor entre "Saldo Antigo >" e "Saldo Atual >" (IN, CHEQUE, DINHEIRO, ..., OUT).
            $hasMovement = $false
            for ($k = $r + 1; $k -le [Math]::Min($r + 8, $r1); $k++) {
                if ($c + 2 -gt $c1) { break }
                $raw = [string]$Values[$k, ($c + 2)]
                $parsed = 0.0
                if ([double]::TryParse($raw, [ref]$parsed) -and $parsed -ne 0) { $hasMovement = $true; break }
            }

            $startRow = $BaseRow + ($r - $r0)
            $startCol = $BaseCol + ($c - $c0)
            $map[$client] = [pscustomobject]@{
                StartRow = $startRow
                EndRow = $startRow + 9
                StartCol = $startCol
                EndCol = $startCol + 2
                HasMovement = $hasMovement
            }
        }
    }
    return $map
}

# Cliente sem bloco de IN no Diario mas com movimento no dia (OUT, DINHEIRO, ...): recebe so o print do Saldo Clientes.
# 04/12/2026: o 29 so teve DINHEIRO 600000 e ficou de fora quando a regra olhava so o OUT.
function Get-SaldoOnlyClients {
    param([object]$SaldoBlockMap, [string[]]$DiarioClients)
    return @($SaldoBlockMap.Keys | Where-Object { $DiarioClients -notcontains $_ -and $SaldoBlockMap[$_].HasMovement })
}

# Mesmo cliente com dois blocos no Diario mandaria tudo duas vezes no grupo (04/12/2026: 698 repetido no fim).
function Get-UniqueDiarioBlocks {
    param([object[]]$Blocks)
    $seen = @{}
    foreach ($block in $Blocks) {
        if ($seen.ContainsKey($block.Cliente)) { continue }
        $seen[$block.Cliente] = $true
        $block
    }
}

# Cliente com mais de um OUT no dia recebe tambem o print da aba OUT so com as linhas dele (16/12/2026: 991 e 16).
# Devolve cliente -> linhas da aba (numeracao do Excel), na ordem em que o cliente aparece.
function Get-ClientesComVariosOut {
    param([object[,]]$Values, [int]$BaseRow = 1)
    $rowsByClient = [ordered]@{}
    $r0 = $Values.GetLowerBound(0); $r1 = $Values.GetUpperBound(0)
    $c0 = $Values.GetLowerBound(1)
    for ($r = $r0 + 1; $r -le $r1; $r++) {
        $client = Normalize-Text $Values[$r, ($c0 + 1)]
        if ([string]::IsNullOrWhiteSpace($client)) { continue }
        $raw = [string]$Values[$r, ($c0 + 2)]
        $amount = 0.0
        if (-not [double]::TryParse($raw, [ref]$amount) -or $amount -eq 0) { continue }
        if (-not $rowsByClient.Contains($client)) { $rowsByClient[$client] = New-Object System.Collections.ArrayList }
        [void]$rowsByClient[$client].Add($BaseRow + ($r - $r0))
    }
    $map = [ordered]@{}
    foreach ($client in $rowsByClient.Keys) {
        if ($rowsByClient[$client].Count -gt 1) { $map[$client] = @($rowsByClient[$client]) }
    }
    return $map
}

function Build-OutMap {
    param([object]$Sheet)
    $usedRange = $Sheet.Range("A1:E" + $Sheet.UsedRange.Rows.Count)
    $values = $usedRange.Value2
    if ($null -eq $values) { return [ordered]@{} }
    $map = Get-ClientesComVariosOut -Values $values -BaseRow 1
    Write-PrepareLog ("Aba OUT: clientes com mais de um OUT: {0}" -f (@($map.Keys) -join ", "))
    return $map
}

# Print do cabecalho da aba OUT + so as linhas do cliente, como se tivesse filtrado o CLIENT na mao.
function Export-OutImage {
    param([object]$Sheet, [int[]]$Rows, [string]$OutputPath)
    if ($Sheet.FilterMode) { try { $Sheet.ShowAllData() } catch {} }
    $lastRow = ($Rows | Measure-Object -Maximum).Maximum
    $hidden = New-Object System.Collections.ArrayList
    try {
        for ($r = 2; $r -le $lastRow; $r++) {
            if ($Rows -contains $r) { continue }
            $Sheet.Rows($r).Hidden = $true
            [void]$hidden.Add($r)
        }
        Export-RangeToImage -Sheet $Sheet -Address "A1:E$lastRow" -OutputPath $OutputPath -Zoom 200 -DisplayGridlines $true
    } finally {
        if ($hidden.Count -gt 0) { $Sheet.Range("A2:A$lastRow").EntireRow.Hidden = $false }
    }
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

# Sempre uma imagem so, com a lista inteira. O Colar manda imagem alta como arquivo, que o WeChat aceita inteira.
function Export-ComprovanteImage {
    param([object]$Sheet, [int]$HeaderRow, [int]$TotalRow, [string]$OutputPath)
    Export-RangeToImage -Sheet $Sheet -Address "E$($HeaderRow):I$($TotalRow)" -OutputPath $OutputPath -Zoom 100 -DisplayGridlines $false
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
    $allBlocks = @(Find-DiarioBlocks -Sheet $diario)
    $blocks = @(Get-UniqueDiarioBlocks -Blocks $allBlocks)
    $repeated = @($allBlocks | Where-Object { $blocks -notcontains $_ } | ForEach-Object { "{0} (linha {1})" -f $_.Cliente, $_.TotalRow })
    if ($repeated.Count -gt 0) { Write-PrepareLog ("AVISO: cliente repetido no Diario, so o primeiro bloco vai: {0}" -f ($repeated -join ", ")) }
    if ($blocks.Count -eq 0) {
        throw "Nao encontrei blocos preenchidos na aba Diario."
    }
    Write-PrepareLog "Blocos preenchidos no Diario: $($blocks.Count)"
    $saldoBlockMap = Build-SaldoBlockMap -Sheet $saldoClientes
    $outSheet = Get-WorksheetByName -Workbook $workbook -Name "OUT"
    $outMap = Build-OutMap -Sheet $outSheet
    $exportOut = {
        param([string]$Client, [string]$SafeClient)
        if (-not $outMap.Contains($Client)) { return "" }
        $path = Join-Path $outputDir ("{0}_out.png" -f $SafeClient)
        Write-PrepareLog "Cliente $Client - OUT linhas $(@($outMap[$Client]) -join ',')"
        Export-OutImage -Sheet $outSheet -Rows @($outMap[$Client]) -OutputPath $path
        return $path
    }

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
        $imagePath = Join-Path $outputDir ("{0}_comprovantes.png" -f $safeClient)
        Export-ComprovanteImage -Sheet $diario -HeaderRow $block.HeaderRow -TotalRow $block.TotalRow -OutputPath $imagePath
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
        $outImagePath = & $exportOut $client $safeClient

        $status = if ([string]::IsNullOrWhiteSpace($groupName)) { "REVISAR_MAPEAMENTO" } else { "OK" }
        $item = [pscustomobject]@{
            Ordem = $index
            Cliente = $client
            GrupoWeChat = $groupName
            Status = $status
            StatusSaldo = $saldoStatus
            Comprovantes = $block.FilledCount
            Imagem = $imagePath
            ImagemSaldo = $saldoImagePath
            ImagemOut = $outImagePath
        }

        [void]$queue.Add($item)
        if ($status -ne "OK") { [void]$review.Add($item) }
        if ($saldoStatus -ne "OK") { [void]$saldoReview.Add($item) }
        Write-PrepareLog "Cliente $client fim - status=$status statusSaldo=$saldoStatus"
    }

    $outOnly = @(Get-SaldoOnlyClients -SaldoBlockMap $saldoBlockMap -DiarioClients @($blocks | ForEach-Object { $_.Cliente }))
    Write-PrepareLog ("Clientes so com saldo (movimento sem IN no Diario): {0}" -f ($outOnly -join ", "))
    foreach ($client in $outOnly) {
        $index++
        Show-Status "Gerando saldo do cliente $client (sem IN)..."
        $groupName = if ($clientMap.ContainsKey($client)) { [string]$clientMap[$client] } else { "" }
        $saldoImagePath = Join-Path $outputDir ("{0}_saldo.png" -f ($client -replace '[\\/:*?"<>|]', '_'))
        Export-SaldoImage -Sheet $saldoClientes -SaldoBlock $saldoBlockMap[$client] -OutputPath $saldoImagePath
        $outImagePath = & $exportOut $client ($client -replace '[\\/:*?"<>|]', '_')
        $status = if ([string]::IsNullOrWhiteSpace($groupName)) { "REVISAR_MAPEAMENTO" } else { "OK" }
        $item = [pscustomobject]@{
            Ordem = $index
            Cliente = $client
            GrupoWeChat = $groupName
            Status = $status
            StatusSaldo = "SO_SALDO"
            Comprovantes = 0
            Imagem = ""
            ImagemSaldo = $saldoImagePath
            ImagemOut = $outImagePath
        }
        [void]$queue.Add($item)
        if ($status -ne "OK") { [void]$review.Add($item) }
        Write-PrepareLog "Cliente $client (sem IN) fim - status=$status"
    }

    $queuePath = Join-Path $outputDir "fila_envio_wechat.csv"
    $queue | Export-Csv -LiteralPath $queuePath -NoTypeInformation -Encoding UTF8

    $previewPath = Join-Path $outputDir "Conferir_Imagens.html"
    $htmlRows = foreach ($item in $queue) {
        $comprovantesHtml = @(([string]$item.Imagem -split '\|') | Where-Object { $_ } | ForEach-Object {
                "<img src=""$([System.IO.Path]::GetFileName($_))"" alt=""Comprovantes"">"
            }) -join "`n"
        if (-not $comprovantesHtml) { $comprovantesHtml = "<p><strong>Sem IN no dia (vai so o saldo).</strong></p>" }
        $saldoImageName = if ([string]::IsNullOrWhiteSpace($item.ImagemSaldo)) { "" } else { [System.IO.Path]::GetFileName($item.ImagemSaldo) }
        $group = [System.Net.WebUtility]::HtmlEncode($item.GrupoWeChat)
        $client = [System.Net.WebUtility]::HtmlEncode($item.Cliente)
        $status = [System.Net.WebUtility]::HtmlEncode($item.Status)
        $statusSaldo = [System.Net.WebUtility]::HtmlEncode($item.StatusSaldo)
        $saldoHtml = if ([string]::IsNullOrWhiteSpace($saldoImageName)) { "<p><strong>Sem imagem de Saldo Clientes.</strong></p>" } else { "<img src=""$saldoImageName"" alt=""Saldo Cliente $client"">" }
        $outHtml = if ([string]::IsNullOrWhiteSpace($item.ImagemOut)) { "" } else { "<h2>OUTs do dia</h2>`n  <img src=""$([System.IO.Path]::GetFileName($item.ImagemOut))"" alt=""OUTs $client"">" }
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
  $outHtml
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
    if ($repeated.Count -gt 0) {
        $saldoWarning = ("ATENCAO: cliente repetido no Diario, foi so o primeiro bloco: {0}`n{1}" -f ($repeated -join ", "), $saldoWarning).Trim()
    }
    $outOnlyLine = if ($outOnly.Count -gt 0) { "Sem IN mas com movimento (vai so o saldo): $($outOnly -join ', ')" } else { "" }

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
