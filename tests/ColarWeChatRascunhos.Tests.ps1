$here = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path (Split-Path -Parent $here) "WeChatColarComum.ps1")

Describe "Test-ChatHeaderMatch" {
    It "aceita o cabecalho do grupo certo, com contagem de membros" {
        Test-ChatHeaderMatch -Group "2026 16群" -HeaderTexts @("2026 16群 (23)") | Should Be $true
    }
    It "nao confunde 16 com 168" {
        Test-ChatHeaderMatch -Group "2026 16群" -HeaderTexts @("2026 168群") | Should Be $false
    }
    It "nao confunde 65 com 65-2" {
        Test-ChatHeaderMatch -Group "2026 65群" -HeaderTexts @("2026 65-2群") | Should Be $false
    }
    It "ignora espacos duplicados do mapa" {
        Test-ChatHeaderMatch -Group "2026  66群" -HeaderTexts @("2026 66群") | Should Be $true
    }
    It "acha nome curto dentro do nome real do grupo" {
        Test-ChatHeaderMatch -Group "156" -HeaderTexts @("Grupo Suq 156") | Should Be $true
    }
    It "aceita grupos com emoji no nome" {
        Test-ChatHeaderMatch -Group "2026 VALEG🍇🍇🍇🍇🍇" -HeaderTexts @("2026 VALEG🍇🍇🍇🍇🍇") | Should Be $true
        Test-ChatHeaderMatch -Group "2026————-1群no群💰" -HeaderTexts @("2026————-1群no群💰 (41)") | Should Be $true
    }
    It "nao confunde o grupo do resumo (so emoji) com outro grupo 2026" {
        Test-ChatHeaderMatch -Group "2026 🫑🫑🫑🫑🫑🫑" -HeaderTexts @("2026 16群") | Should Be $false
        Test-ChatHeaderMatch -Group "2026 🫑🫑🫑🫑🫑🫑" -HeaderTexts @("2026 🫑🫑🫑🫑🫑🫑") | Should Be $true
    }
    It "recusa quando o chat aberto e outro" {
        Test-ChatHeaderMatch -Group "2026 58群" -HeaderTexts @("WeChat", "2026 16群") | Should Be $false
    }
}

Describe "Wait-NewPastedImage" {
    $dir = Join-Path $env:TEMP ("colar_test_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $dir | Out-Null
    try {
        It "detecta o jpg que o WeChat grava ao colar" {
            $watch = Start-PasteWatch -Directory $dir
            try {
                $job = Start-Job -ScriptBlock { param($d) Start-Sleep -Milliseconds 400; [IO.File]::WriteAllBytes((Join-Path $d "1795873521775.jpg"), [byte[]](1, 2, 3)) } -ArgumentList $dir
                Wait-NewPastedImage -Watch $watch -TimeoutMs 5000 | Should Match "1795873521775\.jpg$"
                Receive-Job $job -Wait | Out-Null
            } finally { Stop-PasteWatch -Watch $watch }
        }
        It "devolve vazio quando a colagem nao chegou no WeChat" {
            $watch = Start-PasteWatch -Directory $dir
            try {
                Wait-NewPastedImage -Watch $watch -TimeoutMs 600 | Should BeNullOrEmpty
            } finally { Stop-PasteWatch -Watch $watch }
        }
        It "ignora arquivo que nao e imagem" {
            $watch = Start-PasteWatch -Directory $dir
            try {
                [IO.File]::WriteAllText((Join-Path $dir "x.tmp"), "x")
                Wait-NewPastedImage -Watch $watch -TimeoutMs 600 | Should BeNullOrEmpty
            } finally { Stop-PasteWatch -Watch $watch }
        }
    } finally {
        Remove-Item -LiteralPath $dir -Recurse -Force
    }
}

Describe "Get-StaleWorkbookWarning" {
    $dir = Join-Path $env:TEMP ("colar_test_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $dir | Out-Null
    $workbook = Join-Path $dir "Saldo cliente 27.11.26.xlsx"
    $queue = Join-Path $dir "fila_envio_wechat.csv"
    "x" | Set-Content -LiteralPath $workbook
    "x" | Set-Content -LiteralPath $queue
    "2026-11-28 10:43:09.000 - Planilha: $workbook" | Set-Content -LiteralPath (Join-Path $dir "preparar_wechat_log.txt") -Encoding UTF8
    try {
        It "avisa quando a planilha foi salva depois de gerar a fila" {
            (Get-Item -LiteralPath $queue).LastWriteTime = Get-Date "2026-11-28 10:44:52"
            (Get-Item -LiteralPath $workbook).LastWriteTime = Get-Date "2026-11-28 11:30:48"
            Get-StaleWorkbookWarning -QueuePath $queue | Should Match "salva depois"
        }
        It "fica quieto quando a planilha e anterior a fila" {
            (Get-Item -LiteralPath $workbook).LastWriteTime = Get-Date "2026-11-28 10:41:00"
            Get-StaleWorkbookWarning -QueuePath $queue | Should BeNullOrEmpty
        }
    } finally {
        Remove-Item -LiteralPath $dir -Recurse -Force
    }
}

Describe "Export-FailedQueue" {
    $dir = Join-Path $env:TEMP ("colar_test_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $dir | Out-Null
    try {
        It "grava as linhas da fila no mesmo formato, para rodar de novo" {
            $items = @(
                [pscustomobject]@{ Ordem = 1; Cliente = "116A"; GrupoWeChat = "2026 116A群"; Status = "OK"; StatusSaldo = "OK"; Comprovantes = 34; Imagem = "a.png"; ImagemSaldo = "b.png" }
            )
            $path = Export-FailedQueue -Items $items -Directory $dir
            $rows = @(Import-Csv -LiteralPath $path -Encoding UTF8)
            $rows.Count | Should Be 1
            $rows[0].Cliente | Should Be "116A"
            $rows[0].GrupoWeChat | Should Be "2026 116A群"
            $rows[0].Status | Should Be "OK"
        }
        It "nao cria arquivo quando nada falhou" {
            Export-FailedQueue -Items @() -Directory $dir | Should BeNullOrEmpty
        }
    } finally {
        Remove-Item -LiteralPath $dir -Recurse -Force
    }
}

Describe "Get-StaleWorkbookWarning no resumo" {
    $dir = Join-Path $env:TEMP ("colar_test_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $dir | Out-Null
    $workbook = Join-Path $dir "Saldo cliente.xlsx"
    $queue = Join-Path $dir "fila_resumo_grupo_wechat.csv"
    "x" | Set-Content -LiteralPath $workbook
    "x" | Set-Content -LiteralPath $queue
    "2026-11-28 20:12:33.766 - Planilha: $workbook" | Set-Content -LiteralPath (Join-Path $dir "preparar_resumo_grupo_log.txt") -Encoding UTF8
    try {
        It "le o log do preparar resumo" {
            (Get-Item -LiteralPath $queue).LastWriteTime = Get-Date "2026-11-28 11:27:46"
            (Get-Item -LiteralPath $workbook).LastWriteTime = Get-Date "2026-11-28 11:30:48"
            Get-StaleWorkbookWarning -QueuePath $queue -PrepareLogName "preparar_resumo_grupo_log.txt" -PrepareStep "5 - Rodar Resumo Grupo WeChat" | Should Match "5 - Rodar Resumo"
        }
    } finally {
        Remove-Item -LiteralPath $dir -Recurse -Force
    }
}

Describe "Get-QueueImagePaths" {
    It "separa as partes de um bloco alto" {
        $paths = @(Get-QueueImagePaths "C:\x\652_comprovantes_1de2.png|C:\x\652_comprovantes_2de2.png")
        $paths.Count | Should Be 2
        $paths[1] | Should Be "C:\x\652_comprovantes_2de2.png"
    }
    It "aceita uma imagem so" {
        @(Get-QueueImagePaths "C:\x\16_comprovantes.png").Count | Should Be 1
    }
    It "cliente so com OUT nao tem comprovante" {
        @(Get-QueueImagePaths "").Count | Should Be 0
    }
}

Describe "Get-MissingSaldoWarning" {
    It "avisa quem vai sem imagem de saldo (02/12: todos)" {
        $items = @(
            [pscustomobject]@{ Cliente = "116A"; StatusSaldo = "REVISAR_SALDO_CLIENTES"; ImagemSaldo = "" },
            [pscustomobject]@{ Cliente = "VALEG"; StatusSaldo = "NAO_PRECISA"; ImagemSaldo = "" },
            [pscustomobject]@{ Cliente = "16"; StatusSaldo = "OK"; ImagemSaldo = "C:\x\16_saldo.png" }
        )
        $warning = Get-MissingSaldoWarning -Items $items
        $warning | Should Match "116A"
        $warning | Should Not Match "VALEG"
        $warning | Should Not Match "16[^A]"
    }
    It "fica quieto quando todos tem saldo" {
        Get-MissingSaldoWarning -Items @([pscustomobject]@{ Cliente = "16"; StatusSaldo = "OK"; ImagemSaldo = "C:\x\16_saldo.png" }) | Should BeNullOrEmpty
    }
}

Describe "Copy-ImageToClipboard" {
    Add-Type -AssemblyName System.Drawing
    $dir = Join-Path $env:TEMP ("colar_test_" + [guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $dir | Out-Null
    function New-TestPng([string]$Path, [int]$Height) {
        $bmp = New-Object Drawing.Bitmap 20, $Height
        try { $bmp.Save($Path, [Drawing.Imaging.ImageFormat]::Png) } finally { $bmp.Dispose() }
    }
    try {
        It "imagem alta vai como arquivo, inteira (02/12: 652 com 10702 px so colou assim)" {
            $tall = Join-Path $dir "652_comprovantes.png"
            New-TestPng $tall 10702
            Copy-ImageToClipboard -Path $tall
            $files = [Windows.Forms.Clipboard]::GetFileDropList()
            $files.Count | Should Be 1
            $files[0] | Should Be $tall
        }
        It "imagem normal continua indo como imagem" {
            $small = Join-Path $dir "16_comprovantes.png"
            New-TestPng $small 600
            Copy-ImageToClipboard -Path $small
            [Windows.Forms.Clipboard]::ContainsImage() | Should Be $true
            [Windows.Forms.Clipboard]::ContainsFileDropList() | Should Be $false
        }
    } finally {
        [Windows.Forms.Clipboard]::Clear()
        Remove-Item -LiteralPath $dir -Recurse -Force
    }
}
