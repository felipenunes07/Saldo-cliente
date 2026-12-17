$here = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path (Split-Path -Parent $here) "PrepararEnvioWeChat.ps1")

# A aba Saldo Clientes chega do Excel como Value2: matriz [linha, coluna] comecando em 1.
function New-SaldoValues {
    param([object[][]]$Rows)
    $cols = ($Rows | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum
    $values = [Array]::CreateInstance([object], [int[]]@($Rows.Count, $cols), [int[]]@(1, 1))
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        for ($c = 0; $c -lt $Rows[$r].Count; $c++) { $values[($r + 1), ($c + 1)] = $Rows[$r][$c] }
    }
    return ,$values
}

function New-SaldoBlockRows {
    param([object]$Client, [string]$Label, [double]$In, [double]$Out, [double]$Dinheiro = 0)
    return @(
        @($Client, $Label, 1000.0),
        @("2026-12-02", "IN", $In),
        @($null, "CHEQUE", 0.0),
        @($null, "DINHEIRO", $Dinheiro),
        @($null, "CHQ DEVOLVIDO", 0.0),
        @($null, "TX CHEQUE", 0.0),
        @($null, "NO CAIU", 0.0),
        @($null, "REPETIU", 0.0),
        @($null, "OUT", $Out),
        @($Client, "Saldo Atual >", 1000.0 + $In + $Dinheiro + $Out),
        @($null, $null, $null)
    )
}

Describe "Test-SaldoAntigoLabel" {
    It "aceita o rotulo normal" {
        Test-SaldoAntigoLabel "Saldo Antigo >" | Should Be $true
    }
    It "aceita o rotulo com erro de digitacao da planilha de 02/12" {
        Test-SaldoAntigoLabel "Saldo Antiigo >" | Should Be $true
    }
    It "nao confunde com Saldo Atual" {
        Test-SaldoAntigoLabel "Saldo Atual >" | Should Be $false
    }
}

Describe "Get-SaldoBlocksFromValues" {
    $rows = @()
    $rows += New-SaldoBlockRows -Client ([double]66) -Label "Saldo Antiigo >" -In 14216 -Out 0
    $rows += New-SaldoBlockRows -Client ([double]29) -Label "Saldo Antiigo >" -In 0 -Out -338100
    $rows += New-SaldoBlockRows -Client "116A" -Label "Saldo Antigo >" -In 601631 -Out -516387
    $map = Get-SaldoBlocksFromValues -Values (New-SaldoValues $rows) -BaseRow 1 -BaseCol 1

    It "acha todos os blocos, mesmo com o rotulo digitado errado" {
        @($map.Keys) -join "," | Should Be "66,29,116A"
    }
    It "guarda o endereco do bloco (10 linhas x 3 colunas)" {
        $map["29"].StartRow | Should Be 12
        $map["29"].EndRow | Should Be 21
        $map["29"].StartCol | Should Be 1
        $map["29"].EndCol | Should Be 3
    }
    It "marca quem teve movimento no dia" {
        $map["29"].HasMovement | Should Be $true
        $map["66"].HasMovement | Should Be $true
    }
}

Describe "Get-SaldoOnlyClients" {
    $rows = @()
    $rows += New-SaldoBlockRows -Client ([double]66) -Label "Saldo Antigo >" -In 14216 -Out 0
    $rows += New-SaldoBlockRows -Client ([double]29) -Label "Saldo Antigo >" -In 0 -Out -338100
    $rows += New-SaldoBlockRows -Client "116A" -Label "Saldo Antigo >" -In 601631 -Out -516387
    $rows += New-SaldoBlockRows -Client ([double]77) -Label "Saldo Antigo >" -In 0 -Out 0
    $rows += New-SaldoBlockRows -Client ([double]30) -Label "Saldo Antigo >" -In 0 -Out 0 -Dinheiro 600000
    $map = Get-SaldoBlocksFromValues -Values (New-SaldoValues $rows)

    It "pega quem teve OUT e nao tem bloco de IN no Diario" {
        @(Get-SaldoOnlyClients -SaldoBlockMap $map -DiarioClients @("66", "116A")) -contains "29" | Should Be $true
    }
    It "pega quem so teve DINHEIRO no dia (04/12: 29 com 600000)" {
        @(Get-SaldoOnlyClients -SaldoBlockMap $map -DiarioClients @("66", "116A")) -join "," | Should Be "29,30"
    }
    It "deixa de fora quem nao mexeu no dia" {
        @(Get-SaldoOnlyClients -SaldoBlockMap $map -DiarioClients @("66", "116A")) -contains "77" | Should Be $false
    }
}

Describe "Get-UniqueDiarioBlocks" {
    It "o mesmo cliente duas vezes no Diario vai uma vez so (04/12: 698 repetido no fim)" {
        $blocks = @(
            [pscustomobject]@{ Cliente = "698"; HeaderRow = 1045 },
            [pscustomobject]@{ Cliente = "331"; HeaderRow = 3190 },
            [pscustomobject]@{ Cliente = "698"; HeaderRow = 3218 }
        )
        $unique = @(Get-UniqueDiarioBlocks -Blocks $blocks)
        ($unique | ForEach-Object { "{0}@{1}" -f $_.Cliente, $_.HeaderRow }) -join "," | Should Be "698@1045,331@3190"
    }
}

Describe "Get-ClientesComVariosOut" {
    # Aba OUT de 16/12/2026: 991 e 16 com dois OUT cada, linhas vazias no fim com so a data.
    $values = New-SaldoValues @(
        @("Data", "CLIENT", "OUT", "STATUS", "MOTIVO"),
        @(46372.0, 808.0, -598000.0, "OK", "OUT"),
        @(46372.0, 16.0, -294250.0, "OK", "OUT"),
        @(46372.0, "116A", -1070366.0, "OK", "OUT"),
        @(46372.0, 991.0, -119829.0, "OK", "OUT"),
        @(46372.0, 16.0, -46501.0, "OK", "OUT"),
        @(46372.0, 991.0, -27459.0, "OK", "OUT"),
        @(46372.0, "116A", $null, $null, $null),
        @(46372.0, $null, $null, $null, $null)
    )
    $map = Get-ClientesComVariosOut -Values $values

    It "pega so quem teve mais de um OUT, na ordem da aba" {
        @($map.Keys) -join "," | Should Be "16,991"
    }
    It "guarda as linhas de cada OUT do cliente" {
        @($map["991"]) -join "," | Should Be "5,7"
    }
    It "linha sem valor nao conta como OUT" {
        $map.Contains("116A") | Should Be $false
    }
}
