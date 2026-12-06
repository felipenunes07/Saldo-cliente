$here = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path (Split-Path -Parent $here) "RolloverProximoDia.ps1")

Describe "Get-TextoNormalizado" {
    It "aceita o cabecalho com e sem acento, em qualquer caixa" {
        Get-TextoNormalizado ("TRANSFER" + [char]0x00CA + "NCIA") | Should Be "TRANSFERENCIA"
        Get-TextoNormalizado " Transferencia " | Should Be "TRANSFERENCIA"
    }
}

Describe "Get-ParesDiario" {
    It "pareia cada card com o seu TOTAL, pulando os 2 cabecalhos do painel" {
        $pares = Get-ParesDiario -Cabecalhos @(1, 2, 38, 120) -Totais @(113, 140)
        ($pares | ForEach-Object { "{0}-{1}" -f $_[0], $_[1] }) -join "," | Should Be "38-113,120-140"
    }
    It "para quando um card perdeu o TOTAL" {
        { Get-ParesDiario -Cabecalhos @(1, 2, 38, 120, 150) -Totais @(113, 170) } | Should Throw "sem TOTAL"
    }
    It "para quando aparece um TRANSFERENCIA a mais dentro de um card" {
        { Get-ParesDiario -Cabecalhos @(1, 2, 38, 60, 120) -Totais @(113, 140) } | Should Throw "cabecalho a mais"
    }
    It "para quando um cabecalho cai abaixo do proprio TOTAL" {
        { Get-ParesDiario -Cabecalhos @(1, 2, 120, 150) -Totais @(113, 170) } | Should Throw "nao tem cabecalho acima"
    }
}
