param(
    [string]$QueuePath = "",
    [int]$OpenDelayMs = 1200,
    [int]$PasteDelayMs = 1000,
    [int]$OpenTimeoutMs = 6000,
    [int]$PasteConfirmTimeoutMs = 4000,
    [string]$WeChatTempDir = "",
    [switch]$AutoStart,
    [switch]$NoFinalMessage
)

# Cola as imagens do resumo, na ordem da fila, no grupo do WeChat, sem apertar Enter para enviar.
# Se uma imagem nao colar, para naquele grupo: a que falhou e as seguintes vao para
# falhas_colar_resumo_*.csv, para colar de novo sem baguncar a ordem.

$ErrorActionPreference = "Stop"
. (Join-Path $PSScriptRoot "WeChatColarComum.ps1")

if ($MyInvocation.InvocationName -eq '.') { return }

if ([string]::IsNullOrWhiteSpace($QueuePath)) {
    $QueuePath = Select-QueueFile -Title "Escolha a fila do resumo grupo WeChat" -Filter "Fila resumo WeChat (*.csv)|*.csv|Todos os arquivos (*.*)|*.*" -ScriptRoot $PSScriptRoot
}
$QueuePath = (Resolve-Path -LiteralPath $QueuePath).Path
$queueDir = Split-Path -Parent $QueuePath
$items = @(Import-Csv -LiteralPath $QueuePath -Encoding UTF8 | Sort-Object { [int]$_.Ordem })
if ($items.Count -eq 0) {
    throw "Nao encontrei itens na fila:`n$QueuePath"
}
$missing = @($items | Where-Object { -not (Test-Path -LiteralPath $_.Imagem) })
if ($missing.Count -gt 0) {
    $list = ($missing | ForEach-Object { $_.Imagem }) -join [Environment]::NewLine
    throw "Tem imagem faltando na fila:`n$list"
}

Start-ColarLog -QueueDir $queueDir -Prefix "colar_resumo_log"
if ([string]::IsNullOrWhiteSpace($WeChatTempDir)) { $WeChatTempDir = Find-WeChatTempDir }
Write-ColarLog "Fila: $QueuePath"
Write-ColarLog ("Imagens: {0} ({1})" -f $items.Count, (($items | ForEach-Object { $_.Tipo }) -join ", "))
if ($WeChatTempDir) {
    Write-ColarLog "Conferencia de colagem pela pasta: $WeChatTempDir"
} else {
    Write-ColarLog "AVISO: nao achei WeChat Files\...\FileStorage\Temp; colagens nao serao conferidas."
}
$staleWarning = Get-StaleWorkbookWarning -QueuePath $QueuePath -PrepareLogName "preparar_resumo_grupo_log.txt" -PrepareStep "5 - Rodar Resumo Grupo WeChat"
if ($staleWarning) {
    Write-ColarLog "AVISO: $staleWarning"
}

Write-Host ""
Write-Host "Modo rascunho automatico: vou abrir o grupo e colar as imagens do resumo."
Write-Host "NAO vou apertar Enter para enviar."
Write-Host "Nao mexa no mouse/teclado durante a automacao."
Write-Host ""
if (-not $AutoStart) {
    if ($staleWarning) {
        $answer = Read-Host "A planilha mudou depois de gerar as imagens. Digite S para colar mesmo assim"
        if ($answer -notmatch '^[sS]') { throw "Cancelado: gere o resumo de novo." }
    } else {
        Read-Host "Aperte ENTER para iniciar" | Out-Null
    }
} else {
    Start-Sleep -Milliseconds 800
}

$hwnd = Get-WeChatMainWindow
$failedItems = @()
$problems = @()
$done = 0
foreach ($groupInfo in @($items | Group-Object GrupoWeChat)) {
    $group = [string]$groupInfo.Name
    $groupItems = @($groupInfo.Group | Sort-Object { [int]$_.Ordem })
    Write-ColarLog "Grupo: $group"
    try {
        $chat = Open-WeChatChat -Hwnd $hwnd -Group $group -OpenTimeoutMs $OpenTimeoutMs -OpenDelayMs $OpenDelayMs
        Write-ColarLog "  chat aberto ($chat)"
    } catch {
        Write-ColarLog "  ERRO: $($_.Exception.Message)"
        $problems += "- ${group}: $($_.Exception.Message)"
        $failedItems += $groupItems
        $done += $groupItems.Count
        continue
    }
    for ($k = 0; $k -lt $groupItems.Count; $k++) {
        $item = $groupItems[$k]
        $done++
        $tipo = [string]$item.Tipo
        Write-Progress -Activity "Colando resumo no WeChat" -Status "$tipo -> $group" -PercentComplete ([int](($done / $items.Count) * 100))
        Write-ColarLog ("[{0}/{1}] {2}" -f $done, $items.Count, $tipo)
        $status = Send-ImagePaste -Hwnd $hwnd -ImagePath ([string]$item.Imagem) -TempDir $WeChatTempDir -Label $tipo -PasteConfirmTimeoutMs $PasteConfirmTimeoutMs -PasteDelayMs $PasteDelayMs
        if ($status -eq "falhou") {
            $rest = @($groupItems[$k..($groupItems.Count - 1)])
            $problems += ("- {0}: {1} nao colou; parei antes de {2}" -f $group, $tipo, (($rest | Select-Object -Skip 1 | ForEach-Object { $_.Tipo }) -join ", "))
            $failedItems += $rest
            $done += $rest.Count - 1
            break
        }
    }
}
Write-Progress -Activity "Colando resumo no WeChat" -Completed

$failedPath = Export-FailedQueue -Items $failedItems -Directory $queueDir -Prefix "falhas_colar_resumo"
Write-ColarLog ("Fim: {0} de {1} imagens coladas." -f ($items.Count - $failedItems.Count), $items.Count)
foreach ($p in $problems) { Write-ColarLog "FALHOU $p" }

$message = "Resumo colado no WeChat como rascunho. Confira antes de enviar."
if ($failedItems.Count -gt 0) {
    $message = ("ATENCAO: {0} imagem(ns) do resumo nao colaram:`n{1}`n`nPara colar so o que faltou, na ordem, arraste este arquivo em cima do Colar Resumo Grupo WeChat.bat:`n{2}" -f
        $failedItems.Count, ($problems -join "`n"), $failedPath)
}
if ($staleWarning) { $message += "`n`n$staleWarning" }
Write-Host ""
Write-Host $message
if (-not $NoFinalMessage) {
    [Windows.Forms.MessageBox]::Show($message, "Resumo Grupo WeChat") | Out-Null
}
if ($failedItems.Count -gt 0) { exit 2 }
