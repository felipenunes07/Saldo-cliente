param(
    [string]$QueuePath = "",
    [int]$StartAt = 1,
    [int]$OpenDelayMs = 1200,
    [int]$PasteDelayMs = 1000,
    [int]$OpenTimeoutMs = 6000,
    [int]$PasteConfirmTimeoutMs = 4000,
    [string]$WeChatTempDir = "",
    [switch]$AutoStart,
    [switch]$NoFinalMessage,
    [switch]$NoReverse
)

# Cola os rascunhos (comprovantes + saldo) em cada grupo do WeChat, sem apertar Enter para enviar.
# Por padrao cola do ULTIMO para o PRIMEIRO da fila: como o WeChat joga o chat mais recente para o
# topo da lista, colar de tras para frente deixa a barra lateral na mesma ordem da planilha
# (primeiro cliente da planilha = primeiro chat de cima). Use -NoReverse para colar na ordem da fila.
# O que nao passar na conferencia (WeChatColarComum.ps1) vai para falhas_colar_wechat_*.csv.

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "WeChatColarComum.ps1")

if ($MyInvocation.InvocationName -eq '.') { return }

if ([string]::IsNullOrWhiteSpace($QueuePath)) {
    $QueuePath = Select-QueueFile -Title "Escolha a fila de envio WeChat" -Filter "Fila WeChat (*.csv)|*.csv|Todos os arquivos (*.*)|*.*" -ScriptRoot $PSScriptRoot
}
$QueuePath = (Resolve-Path -LiteralPath $QueuePath).Path
$queueDir = Split-Path -Parent $QueuePath
$allItems = @(Import-Csv -LiteralPath $QueuePath -Encoding UTF8)
$items = @($allItems | Where-Object { $_.Status -eq "OK" })
if ($items.Count -eq 0) {
    throw "Nao encontrei itens com Status OK na fila:`n$QueuePath"
}
# Ordem original da fila, guardada para o log e para o CSV de falhas.
$queueOrder = $items
if (-not $NoReverse -and $items.Count -gt 1) {
    $items = @($items[($items.Count - 1)..0])
}
if ($StartAt -lt 1) { $StartAt = 1 }

Start-ColarLog -QueueDir $queueDir -Prefix "colar_wechat_log"
if ([string]::IsNullOrWhiteSpace($WeChatTempDir)) { $WeChatTempDir = Find-WeChatTempDir }
Write-ColarLog "Fila: $QueuePath"
if ($NoReverse) {
    Write-ColarLog "Ordem de colagem: da fila (primeiro -> ultimo)."
} else {
    Write-ColarLog "Ordem de colagem: invertida (ultimo -> primeiro), para a lista do WeChat ficar na ordem da planilha."
}
Write-ColarLog ("Itens OK: {0} (fora da fila por falta de grupo no mapa: {1})" -f $items.Count, (@($allItems | Where-Object { $_.Status -ne "OK" } | ForEach-Object { $_.Cliente }) -join ", "))
if ($WeChatTempDir) {
    Write-ColarLog "Conferencia de colagem pela pasta: $WeChatTempDir"
} else {
    Write-ColarLog "AVISO: nao achei WeChat Files\...\FileStorage\Temp; colagens nao serao conferidas."
}

$staleWarning = Get-StaleWorkbookWarning -QueuePath $QueuePath
if ($staleWarning) {
    Write-ColarLog "AVISO: $staleWarning"
}
$saldoWarning = Get-MissingSaldoWarning -Items $items
if ($saldoWarning) {
    Write-ColarLog "AVISO: $saldoWarning"
    Write-Host "ATENCAO: $saldoWarning"
}

Write-Host ""
Write-Host "Modo rascunho automatico: vou abrir cada grupo e colar as imagens."
Write-Host "NAO vou apertar Enter para enviar."
Write-Host "Nao mexa no mouse/teclado durante a automacao."
Write-Host ""
if (-not $AutoStart) {
    if ($staleWarning -or $saldoWarning) {
        $why = if ($staleWarning) { "A planilha mudou depois de gerar as imagens." } else { "Tem cliente sem imagem de saldo." }
        $answer = Read-Host "$why Digite S para colar mesmo assim"
        if ($answer -notmatch '^[sS]') { throw "Cancelado: rode 2 - Preparar Envio WeChat de novo." }
    } else {
        Read-Host "Aperte ENTER para iniciar" | Out-Null
    }
} else {
    Start-Sleep -Milliseconds 800
}

$hwnd = Get-WeChatMainWindow
$results = @()
$total = $items.Count
for ($i = $StartAt - 1; $i -lt $total; $i++) {
    $item = $items[$i]
    $group = [string]$item.GrupoWeChat
    $client = [string]$item.Cliente
    $result = [pscustomobject]@{ Item = $item; Cliente = $client; Grupo = $group; Chat = ""; Comprovantes = ""; Saldo = ""; Out = ""; Ok = $false; Erro = "" }
    Write-Progress -Activity "Colando rascunhos no WeChat" -Status "Cliente $client -> $group" -PercentComplete ([int](($i + 1) / $total * 100))
    $planilhaPos = [string]$item.Ordem
    if ([string]::IsNullOrWhiteSpace($planilhaPos)) { $planilhaPos = "?" }
    Write-ColarLog ("[{0}/{1}] (planilha #{2}) {3} -> {4}" -f ($i + 1), $total, $planilhaPos, $client, $group)
    try {
        $result.Chat = Open-WeChatChat -Hwnd $hwnd -Group $group -OpenTimeoutMs $OpenTimeoutMs -OpenDelayMs $OpenDelayMs
        Write-ColarLog "  chat aberto ($($result.Chat))"
        $parts = @(Get-QueueImagePaths ([string]$item.Imagem))
        $result.Comprovantes = if ($parts.Count -eq 0) { "sem_imagem" } else { "colado" }
        for ($p = 0; $p -lt $parts.Count; $p++) {
            $label = if ($parts.Count -gt 1) { "comprovantes {0}/{1}" -f ($p + 1), $parts.Count } else { "comprovantes" }
            $status = Send-ImagePaste -Hwnd $hwnd -ImagePath $parts[$p] -TempDir $WeChatTempDir -Label $label -PasteConfirmTimeoutMs $PasteConfirmTimeoutMs -PasteDelayMs $PasteDelayMs
            if ($status -eq "falhou") { $result.Comprovantes = "falhou"; break }
            if ($status -eq "sem_conferencia") { $result.Comprovantes = "sem_conferencia" }
        }
        if ($result.Comprovantes -eq "falhou") {
            $result.Saldo = "nao_tentou"
        } elseif ([string]::IsNullOrWhiteSpace([string]$item.ImagemSaldo)) {
            $result.Saldo = "sem_imagem"
        } else {
            $result.Saldo = Send-ImagePaste -Hwnd $hwnd -ImagePath ([string]$item.ImagemSaldo) -TempDir $WeChatTempDir -Label "saldo" -PasteConfirmTimeoutMs $PasteConfirmTimeoutMs -PasteDelayMs $PasteDelayMs
        }
        # Cliente com mais de um OUT no dia: terceira imagem, a aba OUT filtrada nele.
        if ([string]::IsNullOrWhiteSpace([string]$item.ImagemOut)) {
            $result.Out = "sem_imagem"
        } elseif ($result.Comprovantes -eq "falhou" -or $result.Saldo -eq "falhou") {
            $result.Out = "nao_tentou"
        } else {
            $result.Out = Send-ImagePaste -Hwnd $hwnd -ImagePath ([string]$item.ImagemOut) -TempDir $WeChatTempDir -Label "out" -PasteConfirmTimeoutMs $PasteConfirmTimeoutMs -PasteDelayMs $PasteDelayMs
        }
        $result.Ok = ($result.Comprovantes -ne "falhou" -and $result.Saldo -ne "falhou" -and $result.Out -ne "falhou" -and $result.Out -ne "nao_tentou")
        if (-not $result.Ok) { $result.Erro = "imagem nao colou" }
    } catch {
        $result.Erro = $_.Exception.Message
        Write-ColarLog "  ERRO: $($result.Erro)"
    }
    $results += $result
}
Write-Progress -Activity "Colando rascunhos no WeChat" -Completed

$failed = @($results | Where-Object { -not $_.Ok })
# O CSV de falhas sai sempre na ordem da planilha, nunca na ordem invertida de colagem:
# assim, ao arrastar esse CSV de volta no .bat, ele e invertido de novo e cai na ordem certa.
$failedClients = @($failed | ForEach-Object { [string]$_.Cliente })
$failedItems = @($queueOrder | Where-Object { $failedClients -contains [string]$_.Cliente })
$failedPath = Export-FailedQueue -Items $failedItems -Directory $queueDir -Prefix "falhas_colar_wechat"
Write-ColarLog ("Fim: {0} de {1} clientes com tudo colado." -f ($results.Count - $failed.Count), $results.Count)
foreach ($f in $failed) {
    Write-ColarLog ("FALHOU {0} ({1}): chat={2} comprovantes={3} saldo={4} out={5} {6}" -f $f.Cliente, $f.Grupo, $f.Chat, $f.Comprovantes, $f.Saldo, $f.Out, $f.Erro)
}

$message = "Rascunhos colados no WeChat. Confira antes de enviar."
if ($failed.Count -gt 0) {
    $lines = $failed | ForEach-Object { "- {0}: {1}" -f $_.Cliente, $_.Erro }
    $message = ("ATENCAO: {0} cliente(s) com problema, confira ou cole na mao:`n{1}`n`nPara tentar so esses de novo, arraste este arquivo em cima do 3 - Colar WeChat Rascunhos.bat:`n{2}" -f
        $failed.Count, ($lines -join "`n"), $failedPath)
}
if ($staleWarning) { $message += "`n`n$staleWarning" }
if ($saldoWarning) { $message += "`n`n$saldoWarning" }
Write-Host ""
Write-Host $message
if (-not $NoFinalMessage) {
    [Windows.Forms.MessageBox]::Show($message, "WeChat Rascunhos") | Out-Null
}
if ($failed.Count -gt 0) { exit 2 }
