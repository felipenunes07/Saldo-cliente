# Funcoes de colagem no WeChat Desktop 3.9 usadas por ColarWeChatRascunhos.ps1 e ColarResumoGrupoWeChat.ps1.
# Cada passo e conferido: a janela da frente tem que ser a principal do WeChat, o chat aberto tem que ser
# o grupo pedido, e cada imagem colada tem que aparecer em FileStorage\Temp (o WeChat grava ali todo print
# colado na caixa de mensagem). Nada aqui aperta Enter dentro de um chat.

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
if (-not ("ColarWin32" -as [type])) {
    Add-Type @"
using System;
using System.Runtime.InteropServices;
public class ColarWin32 {
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindow(string cls, string title);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern bool BringWindowToTop(IntPtr hWnd);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, IntPtr pid);
    [DllImport("user32.dll")] public static extern bool AttachThreadInput(uint a, uint b, bool attach);
    [DllImport("kernel32.dll")] public static extern uint GetCurrentThreadId();
    [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
}
"@
}

$script:LogPaths = @()

function Start-ColarLog {
    param([string]$QueueDir, [string]$Prefix)
    $stamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $persistentLogDir = Join-Path $env:LOCALAPPDATA "SaldoClienteWeChat\logs"
    New-Item -ItemType Directory -Force -Path $persistentLogDir | Out-Null
    $script:LogPaths = @(
        (Join-Path $QueueDir "${Prefix}_$stamp.txt"),
        (Join-Path $persistentLogDir "${Prefix}_$stamp.txt")
    )
}

function Write-ColarLog {
    param([string]$Message)
    $line = "{0:yyyy-MM-dd HH:mm:ss.fff} - {1}" -f (Get-Date), $Message
    Write-Host $line
    foreach ($path in $script:LogPaths) {
        try { [IO.File]::AppendAllText($path, $line + [Environment]::NewLine, [Text.Encoding]::UTF8) } catch {}
    }
}

function ConvertTo-ChatKey {
    param([string]$Text)
    if ($null -eq $Text) { return "" }
    return (($Text.Normalize([Text.NormalizationForm]::FormKC) -replace '\s+', ' ').Trim()).ToLowerInvariant()
}

function Test-ChatHeaderMatch {
    param([string]$Group, [string[]]$HeaderTexts)
    $key = ConvertTo-ChatKey $Group
    if ([string]::IsNullOrWhiteSpace($key)) { return $false }
    # "2026 16群 (23)" e o grupo "2026 16群"; "Grupo Suq 156" e o grupo "156"; "2026 168群" nao e "2026 16群".
    $pattern = '(^|[\s(（])' + [regex]::Escape($key) + '($|[\s(（])'
    foreach ($text in $HeaderTexts) {
        if ((ConvertTo-ChatKey $text) -match $pattern) { return $true }
    }
    return $false
}

function Start-PasteWatch {
    param([string]$Directory)
    $watcher = New-Object IO.FileSystemWatcher $Directory
    $watcher.IncludeSubdirectories = $false
    $watcher.NotifyFilter = [IO.NotifyFilters]'FileName'
    $sourceId = "colar_" + [guid]::NewGuid().ToString("N")
    Register-ObjectEvent -InputObject $watcher -EventName Created -SourceIdentifier $sourceId | Out-Null
    $watcher.EnableRaisingEvents = $true
    return [pscustomobject]@{ Watcher = $watcher; SourceId = $sourceId }
}

function Wait-NewPastedImage {
    param([object]$Watch, [int]$TimeoutMs)
    $deadline = (Get-Date).AddMilliseconds($TimeoutMs)
    while ($true) {
        $remaining = ($deadline - (Get-Date)).TotalMilliseconds
        if ($remaining -le 0) { return $null }
        $evt = Wait-Event -SourceIdentifier $Watch.SourceId -Timeout ([int][Math]::Max(1, [Math]::Ceiling($remaining / 1000)))
        if ($null -eq $evt) { return $null }
        Remove-Event -EventIdentifier $evt.EventIdentifier
        $path = [string]$evt.SourceEventArgs.FullPath
        if ($path -match '\.(jpe?g|png|bmp)$') { return $path }
    }
}

function Stop-PasteWatch {
    param([object]$Watch)
    if ($null -eq $Watch) { return }
    $Watch.Watcher.EnableRaisingEvents = $false
    Unregister-Event -SourceIdentifier $Watch.SourceId -ErrorAction SilentlyContinue
    Get-Event -SourceIdentifier $Watch.SourceId -ErrorAction SilentlyContinue | Remove-Event
    $Watch.Watcher.Dispose()
}

function Get-StaleWorkbookWarning {
    param([string]$QueuePath, [string]$PrepareLogName = "preparar_wechat_log.txt", [string]$PrepareStep = "2 - Preparar Envio WeChat")
    $logPath = Join-Path (Split-Path -Parent $QueuePath) $PrepareLogName
    if (-not (Test-Path -LiteralPath $logPath)) { return $null }
    $line = Get-Content -LiteralPath $logPath -Encoding UTF8 | Where-Object { $_ -match ' - Planilha: ' } | Select-Object -First 1
    if (-not $line) { return $null }
    $workbook = ($line -split ' - Planilha: ', 2)[1].Trim()
    if (-not (Test-Path -LiteralPath $workbook)) { return $null }
    $queueTime = (Get-Item -LiteralPath $QueuePath).LastWriteTime
    $workbookTime = (Get-Item -LiteralPath $workbook).LastWriteTime
    if ($workbookTime -le $queueTime.AddMinutes(1)) { return $null }
    return ("A planilha foi salva depois de gerar as imagens (planilha {0:HH:mm}, fila {1:HH:mm}). " +
        "As imagens podem estar desatualizadas: rode {2} de novo.`n{3}") -f $workbookTime, $queueTime, $PrepareStep, $workbook
}

# Grava as linhas da fila que falharam, no mesmo formato, para arrastar em cima do .bat e colar so elas.
function Export-FailedQueue {
    param([object[]]$Items, [string]$Directory, [string]$Prefix = "falhas_colar_wechat")
    if (@($Items).Count -eq 0) { return $null }
    $path = Join-Path $Directory ("{0}_{1:yyyyMMdd_HHmmss}.csv" -f $Prefix, (Get-Date))
    $Items | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
    return $path
}

# Coluna Imagem da fila: bloco alto vem dividido em partes separadas por "|"; cliente so com OUT vem vazio.
function Get-QueueImagePaths {
    param([string]$Value)
    return @(([string]$Value -split '\|') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

# Em 02/12/2026 a fila saiu sem nenhuma imagem de saldo e a colagem seguiu calada.
function Get-MissingSaldoWarning {
    param([object[]]$Items)
    $missing = @($Items | Where-Object { [string]::IsNullOrWhiteSpace([string]$_.ImagemSaldo) -and $_.StatusSaldo -ne "NAO_PRECISA" })
    if ($missing.Count -eq 0) { return $null }
    return ("{0} cliente(s) vao SEM imagem de saldo: {1}. Confira a aba Saldo Clientes e rode 2 - Preparar Envio WeChat de novo." -f
        $missing.Count, (($missing | ForEach-Object { $_.Cliente }) -join ", "))
}

function Find-WeChatTempDir {
    $root = Join-Path ([Environment]::GetFolderPath("MyDocuments")) "WeChat Files"
    if (-not (Test-Path -LiteralPath $root)) { return $null }
    Get-ChildItem -LiteralPath $root -Directory |
        ForEach-Object { Join-Path $_.FullName "FileStorage\Temp" } |
        Where-Object { Test-Path -LiteralPath $_ } |
        Sort-Object { (Get-Item -LiteralPath $_).LastWriteTime } -Descending |
        Select-Object -First 1
}

function Select-QueueFile {
    param([string]$Title, [string]$Filter, [string]$ScriptRoot)
    $dialog = New-Object System.Windows.Forms.OpenFileDialog
    $dialog.Title = $Title
    $dialog.Filter = $Filter
    $baseDir = Join-Path $ScriptRoot "2026"
    if (-not (Test-Path -LiteralPath $baseDir)) {
        $baseDir = Join-Path $env:USERPROFILE "Dropbox\ETH\Saldo cliente\2026"
    }
    if (Test-Path -LiteralPath $baseDir) { $dialog.InitialDirectory = $baseDir }
    $dialog.Multiselect = $false
    $form = New-Object System.Windows.Forms.Form
    $form.TopMost = $true
    $result = $dialog.ShowDialog($form)
    $form.Dispose()
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) { return $dialog.FileName }
    throw "Nenhuma fila foi selecionada."
}

# Imagem alta (lista grande de comprovantes) vai como arquivo: como bitmap o WeChat nao cola acima de ~10000 px
# (652 e 1 em 01/12 e 02/12/2026), mas o mesmo PNG de 10702 px colou inteiro quando o Felipe colou o arquivo.
function Copy-ImageToClipboard {
    param([string]$Path, [int]$MaxBitmapHeight = 8000)
    if (-not (Test-Path -LiteralPath $Path)) { throw "Imagem nao encontrada: $Path" }
    $Path = (Resolve-Path -LiteralPath $Path).Path
    $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
    try {
        $image = [Drawing.Image]::FromStream($stream)
        if ($image.Height -gt $MaxBitmapHeight) {
            $files = New-Object Collections.Specialized.StringCollection
            [void]$files.Add($Path)
            [Windows.Forms.Clipboard]::SetFileDropList($files)
        } else {
            $bitmap = New-Object Drawing.Bitmap $image
            [Windows.Forms.Clipboard]::SetImage($bitmap)
        }
    } finally {
        if ($image) { $image.Dispose() }
        $stream.Dispose()
    }
}

# Process.MainWindowHandle do WeChat pode ser a janela "Image Preview" ou um chat destacado;
# a janela principal do WeChat 3.9 tem sempre a classe WeChatMainWndForPC.
function Get-WeChatMainWindow {
    # [NullString]::Value: um $null aqui vira "" e o FindWindow passa a exigir janela sem titulo.
    $hwnd = [ColarWin32]::FindWindow("WeChatMainWndForPC", [NullString]::Value)
    if ($hwnd -eq [IntPtr]::Zero) {
        throw "Nao encontrei a janela principal do WeChat. Abra o WeChat Desktop e deixe logado antes de rodar."
    }
    return $hwnd
}

function Set-WeChatForeground {
    param([IntPtr]$Hwnd)
    for ($try = 1; $try -le 6; $try++) {
        if ([ColarWin32]::GetForegroundWindow() -eq $Hwnd) { return }
        if ([ColarWin32]::IsIconic($Hwnd)) { [void][ColarWin32]::ShowWindow($Hwnd, 9) }
        # O Windows so deixa trocar a janela da frente para quem recebeu a ultima tecla: um ALT solto
        # e o AttachThreadInput liberam isso quando o foco esta no console.
        [ColarWin32]::keybd_event(0x12, 0, 0, [UIntPtr]::Zero)
        [ColarWin32]::keybd_event(0x12, 0, 2, [UIntPtr]::Zero)
        $foreThread = [ColarWin32]::GetWindowThreadProcessId([ColarWin32]::GetForegroundWindow(), [IntPtr]::Zero)
        $myThread = [ColarWin32]::GetCurrentThreadId()
        $attached = $false
        if ($foreThread -ne 0 -and $foreThread -ne $myThread) {
            $attached = [ColarWin32]::AttachThreadInput($myThread, $foreThread, $true)
        }
        try {
            [void][ColarWin32]::BringWindowToTop($Hwnd)
            [void][ColarWin32]::SetForegroundWindow($Hwnd)
        } finally {
            if ($attached) { [void][ColarWin32]::AttachThreadInput($myThread, $foreThread, $false) }
        }
        Start-Sleep -Milliseconds (150 * $try)
    }
    if ([ColarWin32]::GetForegroundWindow() -ne $Hwnd) {
        throw "Nao consegui trazer o WeChat para frente (outra janela ficou na frente)."
    }
}

function Send-WeChatKeys {
    param([IntPtr]$Hwnd, [string]$Keys, [int]$DelayMs = 250)
    Set-WeChatForeground -Hwnd $Hwnd
    [Windows.Forms.SendKeys]::SendWait($Keys)
    Start-Sleep -Milliseconds $DelayMs
}

# Nome do chat aberto: textos no topo da area de conversa (a direita da lista de chats).
function Get-ChatHeaderTexts {
    param([IntPtr]$Hwnd)
    try {
        $window = [Windows.Automation.AutomationElement]::FromHandle($Hwnd)
        $bounds = $window.Current.BoundingRectangle
        $condition = New-Object Windows.Automation.PropertyCondition(
            [Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::Text)
        $texts = @()
        foreach ($element in $window.FindAll([Windows.Automation.TreeScope]::Descendants, $condition)) {
            $rect = $element.Current.BoundingRectangle
            if ($rect.IsEmpty -or ($rect.Top - $bounds.Top) -gt 90 -or ($rect.Left - $bounds.Left) -lt 300) { continue }
            $name = [string]$element.Current.Name
            if (-not [string]::IsNullOrWhiteSpace($name)) { $texts += $name }
        }
        return $texts
    } catch {
        return @()
    }
}

# Enter com o foco na caixa de mensagem enviaria o nome do grupo como texto para o chat aberto.
function Test-FocusInSearchBox {
    param([IntPtr]$Hwnd)
    try {
        $focused = [Windows.Automation.AutomationElement]::FocusedElement
        $window = [Windows.Automation.AutomationElement]::FromHandle($Hwnd)
        $rect = $focused.Current.BoundingRectangle
        if ($rect.IsEmpty) { return $null }
        return (($rect.Top - $window.Current.BoundingRectangle.Top) -lt 90)
    } catch {
        return $null
    }
}

# Devolve "conferido" (nome do chat lido na tela) ou "sem_conferencia" (tela nao legivel; esperou OpenDelayMs).
# Se a tela mostra outro chat, aperta ESC e lanca erro: nada e colado no grupo errado.
# Tenta duas vezes: em 02/12 o WeChat ainda estava preso na imagem gigante do cliente anterior e nao trocou de chat.
function Open-WeChatChat {
    param([IntPtr]$Hwnd, [string]$Group, [int]$OpenTimeoutMs = 6000, [int]$OpenDelayMs = 1200)
    try {
        return Open-WeChatChatOnce -Hwnd $Hwnd -Group $Group -OpenTimeoutMs $OpenTimeoutMs -OpenDelayMs $OpenDelayMs
    } catch {
        Write-ColarLog "  abrir chat falhou, tentando de novo: $($_.Exception.Message)"
        Start-Sleep -Milliseconds 2500
        return Open-WeChatChatOnce -Hwnd $Hwnd -Group $Group -OpenTimeoutMs $OpenTimeoutMs -OpenDelayMs $OpenDelayMs
    }
}

function Open-WeChatChatOnce {
    param([IntPtr]$Hwnd, [string]$Group, [int]$OpenTimeoutMs, [int]$OpenDelayMs)
    Set-Clipboard -Value $Group
    Send-WeChatKeys -Hwnd $Hwnd -Keys "^f" -DelayMs 300
    Send-WeChatKeys -Hwnd $Hwnd -Keys "^a" -DelayMs 120
    Send-WeChatKeys -Hwnd $Hwnd -Keys "^v" -DelayMs 800
    if ((Test-FocusInSearchBox -Hwnd $Hwnd) -eq $false) {
        throw "O cursor nao estava na busca do WeChat; nao apertei Enter para nao enviar texto."
    }
    Send-WeChatKeys -Hwnd $Hwnd -Keys "{ENTER}" -DelayMs 300

    $deadline = (Get-Date).AddMilliseconds($OpenTimeoutMs)
    $lastTexts = @()
    while ((Get-Date) -lt $deadline) {
        $lastTexts = @(Get-ChatHeaderTexts -Hwnd $Hwnd)
        if (Test-ChatHeaderMatch -Group $Group -HeaderTexts $lastTexts) { return "conferido" }
        Start-Sleep -Milliseconds 300
    }
    if ($lastTexts.Count -eq 0) {
        Start-Sleep -Milliseconds $OpenDelayMs
        return "sem_conferencia"
    }
    [Windows.Forms.SendKeys]::SendWait("{ESC}")
    throw ("O chat aberto nao e o grupo '{0}' (topo da tela: {1})." -f $Group, ($lastTexts -join " | "))
}

# Devolve "colado", "falhou" ou "sem_conferencia" (sem pasta Temp; esperou PasteDelayMs).
function Send-ImagePaste {
    param([IntPtr]$Hwnd, [string]$ImagePath, [string]$TempDir, [string]$Label,
        [int]$PasteConfirmTimeoutMs = 4000, [int]$PasteDelayMs = 1000)
    for ($attempt = 1; $attempt -le 2; $attempt++) {
        Copy-ImageToClipboard -Path $ImagePath
        $watch = $null
        if ($TempDir) { $watch = Start-PasteWatch -Directory $TempDir }
        try {
            Send-WeChatKeys -Hwnd $Hwnd -Keys "^v" -DelayMs 100
            if ($null -eq $watch) {
                Start-Sleep -Milliseconds $PasteDelayMs
                return "sem_conferencia"
            }
            $pasted = Wait-NewPastedImage -Watch $watch -TimeoutMs $PasteConfirmTimeoutMs
        } finally {
            Stop-PasteWatch -Watch $watch
        }
        if ($pasted) {
            Write-ColarLog ("  {0} colado (tentativa {1}): {2}" -f $Label, $attempt, [IO.Path]::GetFileName($pasted))
            Start-Sleep -Milliseconds 300
            return "colado"
        }
        Write-ColarLog ("  {0} nao apareceu no WeChat (tentativa {1})" -f $Label, $attempt)
    }
    return "falhou"
}
