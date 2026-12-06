<#
    Rollover diario da planilha "Saldo cliente" (ETH) via Excel COM.

    Gera o arquivo do proximo dia util a partir do dia informado:
      1. confere que a planilha do dia e o Historico estao fechados
      2. copia o .xlsx do dia para a pasta do proximo dia util, com a data nova no nome
      3. confere ANTES de mexer em qualquer coisa:
           - nenhum "Saldo Atual >" com erro (#DIV/0!, #REF!, #N/A...)
           - cada card do Diario tem cabecalho e TOTAL no lugar
      4. arquiva IN e OUT no Historico.xlsx (arquivar_historico.py, mesma pasta deste script)
      5. Saldo Clientes: leva "Saldo Atual >" para "Saldo Antigo >"
      6. limpa OUT!A:E, IN!A:E e as linhas de lancamento dos cards do Diario (F:I)
      7. salva e confere. Se qualquer passo falhar, a copia e apagada: nunca fica
         na pasta do dia novo um arquivo igual ao dia anterior com o nome do dia novo.

    Por que Excel COM e nao Python/openpyxl: o openpyxl reescreve a pasta a
    partir do que entende e descarta o resto em silencio. Medido em 04/12/2026
    no arquivo gerado por script: perdeu a lista suspensa da coluna MOTIVO da
    aba OUT (x14:dataValidation), a linha do tempo da Tab.Din, 4 desenhos, o
    estilo e as cores do grafico e as 8 configuracoes de impressao.

    Uso:
      .\RolloverProximoDia.ps1 -WorkbookPath "...\04.12\Saldo  cliente 04.12.26.xlsx"
      .\RolloverProximoDia.ps1 -PickFile
      .\RolloverProximoDia.ps1 -WorkbookPath "..." -WhatIfOnly    (so mostra o plano)
      .\RolloverProximoDia.ps1 -WorkbookPath "..." -SemArquivar   (pula o Historico)
#>
param(
    [string]$WorkbookPath = "",
    [switch]$PickFile,
    [switch]$WhatIfOnly,
    [switch]$SemArquivar,
    [switch]$KeepExcelOpen
)

$ErrorActionPreference = "Stop"
$MESES = @("JAN","FEV","MAR","ABR","MAI","JUN","JUL","AGO","SET","OUT","NOV","DEZ")

function Write-Passo { param([string]$T) Write-Host "  $T" }

# "TRANSFERÊNCIA", "Transferencia", " TRANSFERENCIA " -> "TRANSFERENCIA"
function Get-TextoNormalizado {
    param([string]$Texto)
    $d = $Texto.Trim().Normalize([Text.NormalizationForm]::FormD)
    $sb = New-Object System.Text.StringBuilder
    foreach ($ch in $d.ToCharArray()) {
        if ([Globalization.CharUnicodeInfo]::GetUnicodeCategory($ch) -ne [Globalization.UnicodeCategory]::NonSpacingMark) { [void]$sb.Append($ch) }
    }
    return $sb.ToString().ToUpperInvariant()
}

# Cada card: cabecalho acima do seu TOTAL e abaixo do TOTAL do card anterior.
# Os 2 primeiros cabecalhos sao do painel de conferencia (linhas 1 e 2).
function Get-ParesDiario {
    param([int[]]$Cabecalhos, [int[]]$Totais, [int]$CabecalhosDoPainel = 2)
    if ($Cabecalhos.Count - $Totais.Count -ne $CabecalhosDoPainel) {
        throw "Diario: $($Cabecalhos.Count) cabecalhos TRANSFERENCIA para $($Totais.Count) TOTAIS (esperado $CabecalhosDoPainel a mais, do painel). Algum card esta sem TOTAL ou tem cabecalho a mais. Nada foi alterado."
    }
    $cards = @($Cabecalhos | Select-Object -Skip $CabecalhosDoPainel)
    $pares = @()
    for ($i = 0; $i -lt $Totais.Count; $i++) {
        $h = $cards[$i]; $t = $Totais[$i]
        if ($h -ge $t) { throw "Diario: o card do TOTAL da linha $t nao tem cabecalho acima dele (cabecalho achado na linha $h). Nada foi alterado." }
        if ($i -gt 0 -and $h -le $Totais[$i - 1]) { throw "Diario: o cabecalho da linha $h fica antes do TOTAL da linha $($Totais[$i - 1]). Cards misturados. Nada foi alterado." }
        $pares += ,@($h, $t)
    }
    return ,$pares
}

if ($MyInvocation.InvocationName -eq '.') { return }   # dot-source nos testes: so as funcoes

# ---------- 1. localizar o arquivo de origem --------------------------------
if ($PickFile -or [string]::IsNullOrWhiteSpace($WorkbookPath)) {
    Add-Type -AssemblyName System.Windows.Forms
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = "Planilha do Excel (*.xlsx)|*.xlsx"
    $dlg.Title  = "Selecione a planilha do DIA ATUAL (a que sera rolada)"
    $raiz = Join-Path $PSScriptRoot ("{0}" -f (Get-Date).Year)
    if (Test-Path $raiz) { $dlg.InitialDirectory = $raiz }
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) {
        Write-Host "Cancelado."; exit 1
    }
    $WorkbookPath = $dlg.FileName
}
if (-not (Test-Path -LiteralPath $WorkbookPath)) { throw "Arquivo nao encontrado: $WorkbookPath" }
$srcItem = Get-Item -LiteralPath $WorkbookPath
$srcName = $srcItem.Name

# ---------- 2. data de origem e proximo dia util ----------------------------
if ($srcName -notmatch '(\d{2})\.(\d{2})\.(\d{2})\.xlsx$') {
    throw "Nao consegui ler a data do nome do arquivo: '$srcName' (esperado 'Saldo  cliente DD.MM.AA.xlsx')"
}
$dataOrigem = Get-Date -Year (2000 + [int]$Matches[3]) -Month ([int]$Matches[2]) -Day ([int]$Matches[1]) -Hour 0 -Minute 0 -Second 0
$dataDestino = $dataOrigem.AddDays(1)
while ($dataDestino.DayOfWeek -eq [DayOfWeek]::Saturday -or $dataDestino.DayOfWeek -eq [DayOfWeek]::Sunday) {
    $dataDestino = $dataDestino.AddDays(1)
}

# raiz = ...\Saldo cliente  (duas pastas acima de DD.MM)
$pastaDia    = $srcItem.Directory
$pastaMes    = $pastaDia.Parent
$pastaAno    = $pastaMes.Parent
$nomeMesDest = "{0}{1}" -f $MESES[$dataDestino.Month - 1], $dataDestino.Year
if ($dataDestino.Year -eq $dataOrigem.Year) {
    $pastaMesDest = Join-Path $pastaAno.FullName $nomeMesDest
} else {
    # virada de ano: ...\Saldo cliente\<ANO NOVO>\<MES><ANO NOVO>
    $pastaMesDest = Join-Path (Join-Path $pastaAno.Parent.FullName ([string]$dataDestino.Year)) $nomeMesDest
}
$pastaDiaDest = Join-Path $pastaMesDest ($dataDestino.ToString("dd.MM"))
# preserva o nome exato do arquivo de origem, so troca a data (dois espacos incluidos)
$nomeDest = $srcName -replace '\d{2}\.\d{2}\.\d{2}\.xlsx$', ($dataDestino.ToString("dd.MM.yy") + ".xlsx")
$destino  = Join-Path $pastaDiaDest $nomeDest
$historico  = Join-Path $pastaAno.FullName "Historico.xlsx"   # o do ano do dia que esta sendo fechado
$arquivador = Join-Path $PSScriptRoot "arquivar_historico.py"

Write-Host ""
Write-Host "ROLLOVER  $($dataOrigem.ToString('dd/MM/yyyy'))  ->  $($dataDestino.ToString('dd/MM/yyyy')) ($($dataDestino.DayOfWeek))"
Write-Passo "origem   : $($srcItem.FullName)"
Write-Passo "destino  : $destino"
Write-Passo "historico: $(if ($SemArquivar) { 'NAO arquivar (-SemArquivar)' } else { $historico })"

if ($WhatIfOnly) { Write-Host ""; Write-Host "WhatIfOnly: nada foi gravado."; exit 0 }

# ---------- 3. conferencias antes de criar qualquer arquivo ------------------
$lockOrigem = Join-Path $srcItem.DirectoryName ('~$' + $srcName)
if (Test-Path -LiteralPath $lockOrigem) {
    throw "A planilha do dia esta aberta no Excel ($srcName). Salve, feche e rode de novo: o rollover usaria a ultima versao salva."
}
if (-not $SemArquivar) {
    if (-not (Test-Path -LiteralPath $historico))  { throw "Historico nao encontrado: $historico (use -SemArquivar para pular)" }
    if (-not (Test-Path -LiteralPath $arquivador)) { throw "Falta o arquivar_historico.py ao lado deste script: $arquivador" }
    if (Test-Path -LiteralPath (Join-Path (Split-Path $historico) '~$Historico.xlsx')) {
        throw "O Historico.xlsx esta aberto no Excel. Feche sem salvar e rode de novo."
    }
}

$criouPasta = $false
if (-not (Test-Path -LiteralPath $pastaDiaDest)) {
    New-Item -ItemType Directory -Path $pastaDiaDest -Force | Out-Null
    $criouPasta = $true
    Write-Passo "pasta criada"
}
if (Test-Path -LiteralPath $destino) {
    $alt = [IO.Path]::Combine($pastaDiaDest,
        [IO.Path]::GetFileNameWithoutExtension($nomeDest) + " (script " + (Get-Date -Format "HHmm") + ").xlsx")
    Write-Warning "Ja existe planilha para o dia seguinte. Gravando em: $(Split-Path $alt -Leaf)"
    Write-Warning "Compare as duas e apague a que nao servir. O arquivo existente NAO foi tocado."
    $destino = $alt
}

$hashOrigemAntes = (Get-FileHash -LiteralPath $srcItem.FullName -Algorithm MD5).Hash
$excel = $null; $wb = $null; $sucesso = $false; $copiou = $false
$statusHistorico = "nao arquivado (-SemArquivar)"
try {
    Copy-Item -LiteralPath $srcItem.FullName -Destination $destino
    $copiou = $true
    Write-Passo "copia criada"

    # ---------- 4. abrir no Excel ------------------------------------------
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $wb = $excel.Workbooks.Open($destino, 0, $false)   # UpdateLinks=0 (nao atualizar)

    # ----- 4a. Saldo Clientes: ler e conferir tudo antes de escrever --------
    $sc = $wb.Worksheets.Item("Saldo Clientes")
    $trios = @(@(1,2,3), @(5,6,7), @(9,10,11), @(13,14,15), @(17,18,19))  # A/B/C, E/F/G, ...
    $cabecalhos = New-Object System.Collections.Generic.List[int]
    for ($r = 1; $r -le 200; $r++) {
        foreach ($t in $trios) {
            $v = $sc.Cells.Item($r, $t[1]).Value2
            if ($v -is [string] -and $v.Trim().StartsWith("Saldo Anti")) {
                if (-not $cabecalhos.Contains($r)) { $cabecalhos.Add($r) }
            }
        }
    }
    if ($cabecalhos.Count -eq 0) { throw "Nenhum cabecalho 'Saldo Anti...' encontrado na aba Saldo Clientes" }

    $plano = New-Object System.Collections.Generic.List[object]
    $comErro = New-Object System.Collections.Generic.List[string]
    foreach ($h in $cabecalhos) {
        $t = $h + 9
        $temAtual = $false
        foreach ($tr in $trios) {
            $rot = $sc.Cells.Item($t, $tr[1]).Value2
            if ($rot -is [string] -and $rot.Trim().StartsWith("Saldo Atual")) { $temAtual = $true }
        }
        if (-not $temAtual) { throw "Linha $t nao tem 'Saldo Atual >' (cabecalho na linha $h). Estrutura mudou; abortando." }

        foreach ($tr in $trios) {
            $rotulo = $sc.Cells.Item($h, $tr[1]).Value2
            if (-not ($rotulo -is [string])) { continue }     # bloco vago (cliente novo)
            $celAtual = $sc.Cells.Item($t, $tr[2])
            $cli = $sc.Cells.Item($h, $tr[0]).Value2
            # celula com erro: o Value2 vem como um Int32 (-2146826281 para #DIV/0!) e viraria saldo
            if ($excel.WorksheetFunction.IsError($celAtual)) {
                $comErro.Add(("cliente {0}: {1} = {2}" -f $cli, $celAtual.Address($false, $false), $celAtual.Text)); continue
            }
            $novo = $celAtual.Value2
            if ($null -eq $novo) { $novo = 0.0 }
            if (-not ($novo -is [double])) {
                $comErro.Add(("cliente {0}: {1} = '{2}' (nao e numero)" -f $cli, $celAtual.Address($false, $false), $novo)); continue
            }
            $plano.Add([pscustomobject]@{ Cliente = $cli; Linha = $h; Col = $tr; Antigo = $sc.Cells.Item($h, $tr[2]).Value2; Novo = [double]$novo })
        }
    }
    if ($comErro.Count -gt 0) {
        throw ("Saldo Atual com erro, nada foi alterado. Corrija na planilha do dia e rode de novo:`n  " + ($comErro -join "`n  "))
    }

    # ----- 4b. Diario: achar e conferir os cards antes de limpar ------------
    $di = $wb.Worksheets.Item("Diario")
    $ultDi = [int]$di.UsedRange.Row + [int]$di.UsedRange.Rows.Count - 1
    $hdr = New-Object System.Collections.Generic.List[int]
    $tot = New-Object System.Collections.Generic.List[int]
    for ($r = 1; $r -le $ultDi; $r++) {
        for ($c = 6; $c -le 9; $c++) {
            $v = $di.Cells.Item($r,$c).Value2
            if ($v -is [string]) {
                $s = Get-TextoNormalizado $v
                if ($s -eq "TRANSFERENCIA" -and -not $hdr.Contains($r)) { $hdr.Add($r) }
                if ($s -eq "TOTAL"         -and -not $tot.Contains($r)) { $tot.Add($r) }
            }
        }
    }
    $pares = Get-ParesDiario -Cabecalhos $hdr.ToArray() -Totais $tot.ToArray()

    # ----- 5. arquivar no Historico (antes de limpar) -----------------------
    if (-not $SemArquivar) {
        Write-Host ""
        Write-Host "ARQUIVANDO no Historico..."
        & python $arquivador $srcItem.FullName $historico
        $codigo = $LASTEXITCODE
        if ($codigo -eq 0)     { $statusHistorico = "arquivado agora" }
        elseif ($codigo -eq 2) { $statusHistorico = "ja estava arquivado (nada gravado)" }
        else { throw "O arquivamento parou (codigo $codigo). Veja a mensagem acima. Nada foi rolado." }
        Write-Host ""
    }

    # ----- 6a. Saldo Antigo <- Saldo Atual ----------------------------------
    $detalhe = New-Object System.Collections.Generic.List[string]
    foreach ($p in $plano) {
        $sc.Cells.Item($p.Linha, $p.Col[2]).Value2 = $p.Novo
        $sc.Cells.Item($p.Linha, $p.Col[1]).Value2 = "Saldo Antigo >"   # normaliza o typo "Antiigo"
        $detalhe.Add(("  cli {0,6}  linha {1}: {2} -> {3}" -f $p.Cliente, $p.Linha, $p.Antigo, $p.Novo))
    }
    $blocos = $plano.Count

    # ----- 6b. OUT: limpar A:E (a coluna Data tambem) -----------------------
    $out = $wb.Worksheets.Item("OUT")
    $ultOut = [int]$out.UsedRange.Row + [int]$out.UsedRange.Rows.Count - 1
    $linhasOut = 0
    for ($r = 2; $r -le $ultOut; $r++) {
        if ($null -ne $out.Cells.Item($r,2).Value2 -or $null -ne $out.Cells.Item($r,3).Value2) { $linhasOut++ }
    }
    if ($ultOut -ge 2) { $out.Range("A2:E$ultOut").ClearContents() | Out-Null }

    # ----- 6c. IN: limpar A:E (F = REPEAT ALERT e H:L ficam) ----------------
    $inn = $wb.Worksheets.Item("IN")
    # varre so ate a coluna E: a formula da coluna F chega ao fim da planilha
    $ultIn = 1
    foreach ($c in 1..5) {
        $r = [int]$inn.Cells.Item($inn.Rows.Count, $c).End(-4162).Row   # xlUp
        if ($r -gt $ultIn) { $ultIn = $r }
    }
    $linhasIn = 0
    for ($r = 2; $r -le $ultIn; $r++) { if ($null -ne $inn.Cells.Item($r,1).Value2) { $linhasIn++ } }
    if ($ultIn -ge 2) { $inn.Range("A2:E$ultIn").ClearContents() | Out-Null }

    # ----- 6d. Diario: limpar F:I dos cards (E, cabecalho e TOTAL ficam) ----
    $cards = 0; $linhasDi = 0
    foreach ($par in $pares) {
        $h = $par[0]; $t = $par[1]
        $cards++
        for ($r = $h + 1; $r -le $t - 1; $r++) {
            if ($null -ne $di.Cells.Item($r,9).Value2) { $linhasDi++ }
        }
        if ($t - 1 -ge $h + 1) { $di.Range("F$($h+1):I$($t-1)").ClearContents() | Out-Null }
    }

    $wb.Save()
    $wb.Close($true)
    $wb = $null
    $sucesso = $true
}
finally {
    if ($null -ne $wb)    { try { $wb.Close($false) } catch {} }
    if ($null -ne $excel -and -not $KeepExcelOpen) {
        try { $excel.Quit() } catch {}
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    if (-not $sucesso) {
        # nunca deixar na pasta do dia novo uma copia igual ao dia anterior
        if ($copiou -and (Test-Path -LiteralPath $destino)) {
            try { Remove-Item -LiteralPath $destino -Force; Write-Host "  copia incompleta apagada: $(Split-Path $destino -Leaf)" }
            catch { Write-Warning "NAO consegui apagar a copia incompleta: $destino. APAGUE A MAO, ela e igual ao dia anterior." }
        }
        if ($criouPasta -and (Test-Path -LiteralPath $pastaDiaDest) -and -not (Get-ChildItem -LiteralPath $pastaDiaDest -Force)) {
            Remove-Item -LiteralPath $pastaDiaDest -Force
        }
    }
}

# ---------- 7. conferencia ---------------------------------------------------
$hashOrigemDepois = (Get-FileHash -LiteralPath $srcItem.FullName -Algorithm MD5).Hash
$okOrigem = ($hashOrigemAntes -eq $hashOrigemDepois)
$tam = (Get-Item -LiteralPath $destino).Length

Write-Host ""
Write-Host "HISTORICO         : $statusHistorico"
Write-Host "BLOCOS CARREGADOS : $blocos   (esperado 30)"
Write-Host "OUT  linhas limpas: $linhasOut"
Write-Host "IN   linhas limpas: $linhasIn"
Write-Host "DIARIO cards      : $cards  (linhas de lancamento limpas: $linhasDi)"
Write-Host "ARQUIVO           : $destino  ($([math]::Round($tam/1MB,2)) MB)"
Write-Host "ORIGEM INTACTA    : $(if($okOrigem){'sim'}else{'NAO - VERIFIQUE'})"
if (-not $okOrigem) { throw "O arquivo do dia anterior foi alterado. Investigue antes de usar o resultado." }
Write-Host ""
Write-Host "Saldo Antigo atualizado:"
$detalhe | ForEach-Object { Write-Host $_ }
