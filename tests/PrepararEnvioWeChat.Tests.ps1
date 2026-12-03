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
    param([object]$Client, [string]$Label, [double]$In, [double]$Out)
    return @(
        @($Client, $Label, 1000.0),
        @("2026-12-02", "IN", $In),
        @($null, "CHEQUE", 0.0),
        @($null, "DINHEIRO", 0.0),
        @($null, "CHQ DEVOLVIDO", 0.0),
        @($null, "TX CHEQUE", 0.0),
        @($null, "NO CAIU", 0.0),
        @($null, "REPETIU", 0.0),
        @($null, "OUT", $Out),
        @($Client, "Saldo Atual >", 1000.0 + $In + $Out),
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
    It "le o OUT do dia" {
        $map["29"].OutValue | Should Be -338100
        $map["66"].OutValue | Should Be 0
    }
}

Describe "Get-OutOnlyClients" {
    $rows = @()
    $rows += New-SaldoBlockRows -Client ([double]66) -Label "Saldo Antigo >" -In 14216 -Out 0
    $rows += New-SaldoBlockRows -Client ([double]29) -Label "Saldo Antigo >" -In 0 -Out -338100
    $rows += New-SaldoBlockRows -Client "116A" -Label "Saldo Antigo >" -In 601631 -Out -516387
    $rows += New-SaldoBlockRows -Client ([double]77) -Label "Saldo Antigo >" -In 0 -Out 0
    $map = Get-SaldoBlocksFromValues -Values (New-SaldoValues $rows)

    It "pega quem teve OUT e nao tem bloco de IN no Diario" {
        @(Get-OutOnlyClients -SaldoBlockMap $map -DiarioClients @("66", "116A")) -join "," | Should Be "29"
    }
    It "deixa de fora quem nao mexeu no dia" {
        @(Get-OutOnlyClients -SaldoBlockMap $map -DiarioClients @("66", "116A")) -contains "77" | Should Be $false
    }
}

Describe "Split-RowRanges" {
    It "nao divide quando cabe" {
        $ranges = @(Split-RowRanges -FirstRow 10 -RowHeights @(15, 15, 15) -MaxHeight 100)
        $ranges.Count | Should Be 1
        $ranges[0].Start | Should Be 10
        $ranges[0].End | Should Be 12
    }
    It "divide nas linhas, cada parte abaixo do limite" {
        $ranges = @(Split-RowRanges -FirstRow 10 -RowHeights @(40, 40, 40, 40, 40) -MaxHeight 100)
        ($ranges | ForEach-Object { "{0}-{1}" -f $_.Start, $_.End }) -join "," | Should Be "10-11,12-13,14-14"
    }
    It "uma linha maior que o limite vira uma parte sozinha" {
        $ranges = @(Split-RowRanges -FirstRow 1 -RowHeights @(10, 300, 10) -MaxHeight 100)
        ($ranges | ForEach-Object { "{0}-{1}" -f $_.Start, $_.End }) -join "," | Should Be "1-1,2-2,3-3"
    }
}
